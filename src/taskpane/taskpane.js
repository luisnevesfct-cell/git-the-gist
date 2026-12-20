/*
 * Task pane: reads the open email and sends it to Obsidian as a TaskNotes task.
 */

/* global document, navigator, Office */

import { buildNote, buildResourceNote, buildObsidianUri, projectName } from "./note";
import { htmlToMarkdown } from "./markdown";

const DEFAULTS = {
  vault: "Luis Second Brain",
  folder: "TaskNotes/Tasks",
  resourceFolder: "Clippings",
};
// obsidian:// links longer than this are unreliable on some platforms; larger notes go via the clipboard.
const MAX_URI_LENGTH = 8000;

let current = null;

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) return;
  document.getElementById("sideload-msg").style.display = "none";
  document.getElementById("app-body").style.display = "flex";

  const settings = loadSettings();
  document.getElementById("vault").value = settings.vault;
  document.getElementById("folder").value = settings.folder;
  document.getElementById("resource-folder").value = settings.resourceFolder;

  document.getElementById("save").onclick = () => saveToObsidian("task");
  document.getElementById("save-resource").onclick = () => saveToObsidian("resource");
  document.getElementById("save-settings").onclick = saveSettings;

  // Refresh when the user selects a different message while the pane is pinned.
  if (Office.context.mailbox.addHandlerAsync) {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => readMessage());
  }
  readMessage();
});

function loadSettings() {
  const rs = Office.context.roamingSettings;
  return {
    vault: rs.get("vault") || DEFAULTS.vault,
    folder: rs.get("folder") || DEFAULTS.folder,
    resourceFolder: rs.get("resourceFolder") || DEFAULTS.resourceFolder,
  };
}

function saveSettings() {
  const rs = Office.context.roamingSettings;
  rs.set("vault", document.getElementById("vault").value.trim() || DEFAULTS.vault);
  rs.set("folder", document.getElementById("folder").value.trim() || DEFAULTS.folder);
  rs.set(
    "resourceFolder",
    document.getElementById("resource-folder").value.trim() || DEFAULTS.resourceFolder
  );
  rs.saveAsync((r) =>
    showStatus(
      r.status === Office.AsyncResultStatus.Succeeded
        ? "Settings saved."
        : "Could not save settings.",
      r.status === Office.AsyncResultStatus.Succeeded ? "ok" : "error"
    )
  );
}

function getBody(item, coercionType) {
  return new Promise((resolve, reject) => {
    item.body.getAsync(coercionType, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error)
    );
  });
}

/** Returns the body as Markdown, falling back to plain text if the HTML cannot be read or converted. */
async function getBodyMarkdown(item) {
  try {
    const html = await getBody(item, Office.CoercionType.Html);
    const md = htmlToMarkdown(html);
    if (md) return md;
  } catch {
    // fall through to plain text
  }
  return getBody(item, Office.CoercionType.Text);
}

function getFirstCategory(item) {
  return new Promise((resolve) => {
    // Categories need Mailbox requirement set 1.8.
    if (!item.categories || !Office.context.requirements.isSetSupported("Mailbox", "1.8")) {
      resolve(null);
      return;
    }
    item.categories.getAsync((r) => {
      if (
        r.status === Office.AsyncResultStatus.Succeeded &&
        Array.isArray(r.value) &&
        r.value.length > 0
      ) {
        resolve(r.value[0].displayName);
      } else {
        resolve(null);
      }
    });
  });
}

async function readMessage() {
  current = null;
  const item = Office.context.mailbox.item;
  if (!item) {
    showStatus("Open or select an email first.", "error");
    return;
  }
  try {
    const [body, project] = await Promise.all([getBodyMarkdown(item), getFirstCategory(item)]);
    current = {
      subject: item.subject,
      project,
      body,
      fromName: item.from && item.from.displayName,
      fromEmail: item.from && item.from.emailAddress,
      received: item.dateTimeCreated,
    };
    document.getElementById("preview-title").textContent = current.subject || "(no subject)";
    document.getElementById("preview-project").textContent = project
      ? `[[${projectName(project)}]]`
      : "(no category on this email)";
    const snippet = (body || "").trim().slice(0, 300);
    document.getElementById("preview-body").textContent =
      snippet + ((body || "").trim().length > 300 ? "..." : "");
    showStatus("", "");
  } catch (e) {
    showStatus(`Could not read the email: ${e && e.message ? e.message : e}`, "error");
  }
}

async function saveToObsidian(kind) {
  if (!current) {
    await readMessage();
    if (!current) return;
  }
  const settings = loadSettings();
  const vault = settings.vault;
  const folder = kind === "resource" ? settings.resourceFolder : settings.folder;
  const note = kind === "resource" ? buildResourceNote(current) : buildNote(current);

  let uri = buildObsidianUri({ vault, folder, fileName: note.fileName, content: note.content });
  if (uri.length > MAX_URI_LENGTH) {
    const copied = await copyText(note.content);
    if (!copied) {
      showStatus("This email is too long to send directly and the clipboard is blocked.", "error");
      return;
    }
    uri = buildObsidianUri({
      vault,
      folder,
      fileName: note.fileName,
      content: "",
      useClipboard: true,
    });
  }

  // Clicking an anchor is the most reliable way to launch a custom protocol from Outlook (web and desktop).
  const link = document.getElementById("obsidian-link");
  link.href = uri;
  link.click();
  showStatus(`Saved "${note.title}" as a ${kind} in ${vault} / ${folder}.`, "ok");
}

async function copyText(text) {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand("copy");
    document.body.removeChild(ta);
    return ok;
  }
}

function showStatus(text, kind) {
  const el = document.getElementById("status");
  el.textContent = text;
  el.className = `status ${kind || ""}`;
}

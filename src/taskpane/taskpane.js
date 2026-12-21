/*
 * Task pane: reads the open email (or every selected email) and sends each to Obsidian
 * as a TaskNotes task or a Clippings resource.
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

/*
 * State. `queue` holds the selected emails ({ itemId, subject }); `index` is the next one to save.
 * In single-email mode the queue has one entry whose itemId is null (the open item is used).
 * `project` is the first email's category, applied to every email in the selection.
 * `cache` holds the next email's data, read ahead so the save click launches Obsidian immediately.
 */
let queue = [];
let index = 0;
let project = null;
let cache = null;
let generation = 0;
let loadChain = Promise.resolve();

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

  const mailbox = Office.context.mailbox;
  if (mailbox.addHandlerAsync) {
    // Fires when the open item changes (single selection, pinned pane).
    mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => refresh());
    // Fires when several messages are selected (Mailbox 1.13 and later).
    if (Office.EventType.SelectedItemsChanged && supports("1.13")) {
      mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged, () => refresh());
    }
  }
  refresh();
});

function supports(version) {
  return Office.context.requirements.isSetSupported("Mailbox", version);
}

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

/** Reads everything the notes need from an item (the open item or one loaded by ID). */
async function readItem(item) {
  const [body, category] = await Promise.all([getBodyMarkdown(item), getFirstCategory(item)]);
  return {
    subject: item.subject,
    category,
    body,
    fromName: item.from && item.from.displayName,
    fromEmail: item.from && item.from.emailAddress,
    received: item.dateTimeCreated,
  };
}

function getSelectedItems() {
  return new Promise((resolve) => {
    if (!supports("1.13") || !Office.context.mailbox.getSelectedItemsAsync) {
      resolve([]);
      return;
    }
    Office.context.mailbox.getSelectedItemsAsync((r) =>
      resolve(
        r.status === Office.AsyncResultStatus.Succeeded && Array.isArray(r.value) ? r.value : []
      )
    );
  });
}

function loadById(itemId) {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.loadItemByIdAsync(itemId, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error)
    );
  });
}

/** Reads one queued email. Loads are serialised because only one item can be loaded at a time. */
function readQueued(entry) {
  if (!entry.itemId) {
    const item = Office.context.mailbox.item;
    if (!item) return Promise.reject(new Error("Open or select an email first."));
    return readItem(item);
  }
  const run = async () => {
    const item = await loadById(entry.itemId);
    try {
      return await readItem(item);
    } finally {
      await new Promise((res) => item.unloadAsync(() => res()));
    }
  };
  const result = loadChain.then(run, run);
  loadChain = result.catch(() => {});
  return result;
}

/** Rebuilds the queue from the current selection. */
async function refresh() {
  const gen = ++generation;
  queue = [];
  index = 0;
  project = null;
  cache = null;
  showStatus("Reading the selection...", "");

  const selected = (await getSelectedItems()).filter(
    (s) => !s.itemType || s.itemType === "message"
  );
  if (gen !== generation) return;

  if (selected.length > 1 && supports("1.15")) {
    queue = selected.map((s) => ({ itemId: s.itemId, subject: s.subject }));
  } else if (Office.context.mailbox.item) {
    queue = [{ itemId: null, subject: Office.context.mailbox.item.subject }];
  } else if (selected.length === 1 && supports("1.15")) {
    queue = [{ itemId: selected[0].itemId, subject: selected[0].subject }];
  } else {
    render();
    showStatus("Open or select an email first.", "error");
    return;
  }

  try {
    const first = await readQueued(queue[0]);
    if (gen !== generation) return;
    project = first.category;
    cache = { index: 0, msg: first };
    render();
    showStatus("", "");
  } catch (e) {
    if (gen !== generation) return;
    render();
    showStatus(`Could not read the email: ${e && e.message ? e.message : e}`, "error");
  }
}

/** Reads the email at `index` ahead of the next click. */
async function prefetch() {
  const gen = generation;
  const at = index;
  if (at >= queue.length || (cache && cache.index === at)) return;
  try {
    const msg = await readQueued(queue[at]);
    if (gen === generation && index === at) {
      cache = { index: at, msg };
      render();
    }
  } catch {
    // The click handler will retry and report the error.
  }
}

function render() {
  const multi = queue.length > 1;
  const done = index >= queue.length && queue.length > 0;
  const msg = cache && cache.index === index ? cache.msg : null;

  document.getElementById("preview-title").textContent = done
    ? "All selected emails saved."
    : (msg && msg.subject) || (queue[index] && queue[index].subject) || "(no subject)";
  document.getElementById("preview-project").textContent = project
    ? `[[${projectName(project)}]]${multi ? " (from the first email, used for all)" : ""}`
    : "(no category on the first email)";
  const body = (msg && msg.body ? msg.body : "").trim();
  document.getElementById("preview-body").textContent = done
    ? ""
    : body.slice(0, 300) + (body.length > 300 ? "..." : "");

  const progress = document.getElementById("progress");
  const list = document.getElementById("selection");
  list.innerHTML = "";
  if (multi) {
    progress.hidden = false;
    progress.textContent = done
      ? `${queue.length} of ${queue.length} saved`
      : `Email ${index + 1} of ${queue.length}`;
    queue.forEach((q, i) => {
      const li = document.createElement("li");
      li.textContent = q.subject || "(no subject)";
      if (i < index) li.className = "saved";
      if (i === index) li.className = "next";
      list.appendChild(li);
    });
  } else {
    progress.hidden = true;
  }

  const suffix = multi && !done ? ` (${index + 1} of ${queue.length})` : "";
  const taskBtn = document.getElementById("save");
  const resBtn = document.getElementById("save-resource");
  taskBtn.textContent = (multi ? "Save next as task" : "Save as task") + suffix;
  resBtn.textContent = (multi ? "Save next as resource" : "Save as resource") + suffix;
  taskBtn.disabled = resBtn.disabled = done || queue.length === 0;
}

async function saveToObsidian(kind) {
  if (index >= queue.length) return;
  let msg = cache && cache.index === index ? cache.msg : null;
  if (!msg) {
    try {
      msg = await readQueued(queue[index]);
    } catch (e) {
      showStatus(`Could not read the email: ${e && e.message ? e.message : e}`, "error");
      return;
    }
  }
  // Every email in the selection uses the first email's category.
  const data = { ...msg, project };

  const settings = loadSettings();
  const vault = settings.vault;
  const folder = kind === "resource" ? settings.resourceFolder : settings.folder;
  const note = kind === "resource" ? buildResourceNote(data) : buildNote(data);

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

  index += 1;
  cache = null;
  render();
  showStatus(`Saved "${note.title}" as a ${kind} in ${vault} / ${folder}.`, "ok");
  prefetch();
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

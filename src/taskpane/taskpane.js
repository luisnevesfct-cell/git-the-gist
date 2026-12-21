/*
 * Task pane: reads the open email (or every selected email) and sends each to Obsidian
 * as a TaskNotes task or a Clippings resource.
 */

/* global document, navigator, Office, setTimeout, clearTimeout */

import { buildNote, buildResourceNote, buildObsidianUri, projectName } from "./note";
import { htmlToMarkdown } from "./markdown";

const DEFAULTS = {
  vault: "Luis Second Brain",
  folder: "TaskNotes/Tasks",
  resourceFolder: "Clippings",
};
// obsidian:// links longer than this are unreliable on some platforms; larger notes go via the clipboard.
const MAX_URI_LENGTH = 8000;
// Any single Outlook call that takes longer than this is treated as failed, so the pane never hangs.
const CALL_TIMEOUT_MS = 10000;
// Very large HTML bodies (newsletters) are converted from plain text instead, to keep the pane responsive.
const MAX_HTML_LENGTH = 300000;

/**
 * Wraps an Office.js callback API in a promise with a timeout.
 * `start` receives a callback and must call the Office method with it.
 */
function officeCall(label, start, timeoutMs = CALL_TIMEOUT_MS) {
  return new Promise((resolve, reject) => {
    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      reject(new Error(`${label} timed out`));
    }, timeoutMs);
    try {
      start((r) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        if (r && r.status === Office.AsyncResultStatus.Failed) {
          reject(
            new Error(
              `${label} failed: ${r.error && r.error.message ? r.error.message : "unknown error"}`
            )
          );
        } else {
          resolve(r ? r.value : undefined);
        }
      });
    } catch (e) {
      settled = true;
      clearTimeout(timer);
      reject(new Error(`${label} is not available: ${e && e.message ? e.message : e}`));
    }
  });
}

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
  document.addEventListener("keydown", onShortcut);

  const mailbox = Office.context.mailbox;
  if (mailbox.addHandlerAsync) {
    // Fires when the open item changes (single selection, pinned pane).
    mailbox.addHandlerAsync(Office.EventType.ItemChanged, scheduleRefresh);
    // Fires when several messages are selected (Mailbox 1.13 and later).
    if (Office.EventType.SelectedItemsChanged && supports("1.13")) {
      mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged, scheduleRefresh);
    }
  }
  refresh();
});

/**
 * Keyboard shortcuts while the task pane has focus: T saves as task, R saves as resource.
 * (Outlook does not support add-in shortcuts outside the pane, and browsers reserve Ctrl+T.)
 * Ctrl+R and Ctrl+Shift+T / Ctrl+Shift+R are accepted too where the browser lets the pane see them.
 */
function onShortcut(event) {
  const target = event.target;
  const typing =
    target &&
    (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.isContentEditable);
  if (typing || event.altKey || event.metaKey || event.repeat) return;
  const key = (event.key || "").toLowerCase();
  const kind = key === "t" ? "task" : key === "r" ? "resource" : null;
  if (!kind) return;
  event.preventDefault();
  const button = document.getElementById(kind === "task" ? "save" : "save-resource");
  if (!button.disabled) saveToObsidian(kind);
}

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
  return officeCall("Reading the body", (cb) => item.body.getAsync(coercionType, cb));
}

/** Returns the body as Markdown, falling back to plain text if the HTML cannot be read or converted. */
async function getBodyMarkdown(item) {
  try {
    const html = await getBody(item, Office.CoercionType.Html);
    if (html && html.length <= MAX_HTML_LENGTH) {
      const md = htmlToMarkdown(html);
      if (md) return md;
    }
  } catch {
    // fall through to plain text
  }
  return getBody(item, Office.CoercionType.Text);
}

async function getFirstCategory(item) {
  // Categories need Mailbox requirement set 1.8.
  if (!item.categories || !supports("1.8")) return null;
  try {
    const cats = await officeCall("Reading categories", (cb) => item.categories.getAsync(cb));
    return Array.isArray(cats) && cats.length > 0 ? cats[0].displayName : null;
  } catch {
    return null;
  }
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

async function getSelectedItems() {
  if (!supports("1.13") || !Office.context.mailbox.getSelectedItemsAsync) return [];
  try {
    const items = await officeCall("Reading the selection", (cb) =>
      Office.context.mailbox.getSelectedItemsAsync(cb)
    );
    return Array.isArray(items) ? items : [];
  } catch {
    return [];
  }
}

function loadById(itemId) {
  return officeCall("Loading the email", (cb) =>
    Office.context.mailbox.loadItemByIdAsync(itemId, cb)
  );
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
      await officeCall("Unloading the email", (cb) => item.unloadAsync(cb), 3000).catch(() => {});
    }
  };
  const result = loadChain.then(run, run);
  loadChain = result.catch(() => {});
  return result;
}

let refreshTimer = null;

/** Selection events arrive in bursts while the user clicks; wait for them to settle. */
function scheduleRefresh() {
  clearTimeout(refreshTimer);
  refreshTimer = setTimeout(refresh, 250);
}

/** Rebuilds the queue from the current selection. */
async function refresh() {
  const gen = ++generation;
  queue = [];
  index = 0;
  project = null;
  cache = null;

  try {
    const mailbox = Office.context.mailbox;
    if (mailbox.item) {
      // One email open: show it at once, then check whether more are selected.
      queue = [{ itemId: null, subject: mailbox.item.subject }];
      render();
    }
    const selected = (await getSelectedItems()).filter(
      (s) => !s.itemType || String(s.itemType).toLowerCase() === "message"
    );
    if (gen !== generation) return;

    if (selected.length > 1 && supports("1.15")) {
      queue = selected.map((s) => ({ itemId: s.itemId, subject: s.subject }));
    } else if (!mailbox.item) {
      if (selected.length === 1 && supports("1.15")) {
        queue = [{ itemId: selected[0].itemId, subject: selected[0].subject }];
      } else {
        render();
        showStatus("Open or select an email first.", "error");
        return;
      }
    }

    // Show the list straight away; the first email's details follow.
    render();
    showStatus(
      queue.length > 1 ? `Reading the first of ${queue.length} emails...` : "Reading the email...",
      ""
    );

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
  if (index === 0) project = msg.category;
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

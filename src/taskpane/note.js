/*
 * Pure helpers that turn an Outlook message into a TaskNotes-style Markdown note.
 * Kept free of Office.js so they can be tested in Node.
 */

/** Pads a number to two digits. */
const pad = (n) => String(n).padStart(2, "0");

/** Local calendar date as YYYY-MM-DD. */
export function formatDate(date) {
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

/** Local timestamp as YYYY-MM-DDTHH:mm:ss.SSS+HH:MM (the format TaskNotes uses). */
export function formatTimestamp(date) {
  const offset = -date.getTimezoneOffset();
  const sign = offset >= 0 ? "+" : "-";
  const abs = Math.abs(offset);
  const ms = String(date.getMilliseconds()).padStart(3, "0");
  return (
    `${formatDate(date)}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}.${ms}` +
    `${sign}${pad(Math.floor(abs / 60))}:${pad(abs % 60)}`
  );
}

/** Escapes a value for a double-quoted YAML string. */
export function yamlQuote(value) {
  return `"${String(value).replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`;
}

/** Project note name: the category with an underscore prefix, matching the vault's project notes. */
export function projectName(category) {
  const name = linkSafe(category || "");
  if (!name) return "";
  return name.startsWith("_") ? name : `_${name}`;
}

/** Removes characters that break an Obsidian wikilink. */
export function linkSafe(value) {
  return String(value)
    .replace(/[[\]|#^]/g, "")
    .trim();
}

/** Makes a title safe to use as a file name on Windows, macOS and Linux. */
export function fileSafe(value) {
  const cleaned = String(value)
    .replace(/[<>:"/\\|?*#^[\]]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/, "");
  return (cleaned || "Untitled email").slice(0, 120);
}

/** Tidies a plain-text email body: normalises line endings and collapses long runs of blank lines. */
export function tidyBody(text) {
  return String(text || "")
    .replace(/\r\n?/g, "\n")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/**
 * Builds the note.
 * @param {object} msg
 * @param {string} msg.subject
 * @param {string|null} msg.project   First Outlook category, or null.
 * @param {string} msg.body           Body (Markdown or plain text).
 * @param {string} [msg.fromName]
 * @param {string} [msg.fromEmail]
 * @param {Date}   [msg.received]
 * @param {Date}   [now]
 * @returns {{ title: string, fileName: string, content: string }}
 */
export function buildNote(msg, now = new Date()) {
  const title = (msg.subject || "").trim() || "Untitled email";
  const stamp = formatTimestamp(now);
  const project = projectName(msg.project);
  const received = msg.received instanceof Date && !isNaN(msg.received) ? msg.received : null;

  const lines = [
    "---",
    `title: ${yamlQuote(title)}`,
    "status: todo",
    "priority: normal",
    `scheduled: ${formatDate(received || now)}`,
  ];
  if (project) {
    lines.push("projects:", `  - ${yamlQuote(`[[${project}]]`)}`);
  } else {
    lines.push("projects: []");
  }
  lines.push(`dateCreated: ${stamp}`, `dateModified: ${stamp}`, "tags:", "  - task", "---");

  const body = tidyBody(msg.body);
  if (body) lines.push(body, "");

  const sender = [msg.fromName, msg.fromEmail ? `<${msg.fromEmail}>` : ""]
    .filter(Boolean)
    .join(" ");
  const sourceParts = ["email"];
  if (sender) sourceParts.push(`from ${sender}`);
  let source = `Source: ${sourceParts.join(" ")}`;
  if (received) {
    source += `, ${received.toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric" })}`;
  }
  lines.push(source);

  return { title, fileName: fileSafe(title), content: lines.join("\n") + "\n" };
}

/** Builds the obsidian://new URI. Uses the clipboard parameter when the content is passed that way. */
export function buildObsidianUri({ vault, folder, fileName, content, useClipboard = false }) {
  const path = `${folder.replace(/\\/g, "/").replace(/^\/+|\/+$/g, "")}/${fileName}`;
  let uri = `obsidian://new?vault=${encodeURIComponent(vault)}&file=${encodeURIComponent(path)}`;
  uri += useClipboard ? "&clipboard=true" : `&content=${encodeURIComponent(content)}`;
  return uri;
}

/** Short plain-text description from the start of a Markdown body. */
export function describe(body, max = 160) {
  const text = String(body || "")
    .split("\n")
    .filter((line) => !/^\s*\|/.test(line))
    .join(" ")
    .replace(/!?\[([^\]]*)\]\([^)]*\)/g, "$1")
    .replace(/[#*_`>|]/g, "")
    .replace(/\s+/g, " ")
    .trim();
  return text.length > max ? `${text.slice(0, max - 3).trimEnd()}...` : text;
}

/**
 * Builds a resource note in the Obsidian Web Clipper "Clippings" format.
 */
export function buildResourceNote(msg, now = new Date()) {
  const title = (msg.subject || "").trim() || "Untitled email";
  const project = projectName(msg.project);
  const received = msg.received instanceof Date && !isNaN(msg.received) ? msg.received : null;
  const author = linkSafe(msg.fromName || msg.fromEmail || "");
  const body = tidyBody(msg.body);

  const lines = [
    "---",
    `title: ${yamlQuote(title)}`,
    `source: ${yamlQuote(msg.fromEmail ? `mailto:${msg.fromEmail}` : "email")}`,
  ];
  if (author) lines.push("author:", `  - ${yamlQuote(`[[${author}]]`)}`);
  if (received) lines.push(`published: ${formatDate(received)}`);
  lines.push(`created: ${formatDate(now)}`, `description: ${yamlQuote(describe(body))}`);
  if (project) lines.push("projects:", `  - ${yamlQuote(`[[${project}]]`)}`);
  lines.push("tags:", '  - "clippings"', "---");
  if (body) lines.push(body);

  return { title, fileName: fileSafe(title), content: lines.join("\n") + "\n" };
}

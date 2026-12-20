/*
 * Converts an Outlook HTML email body to Markdown.
 */

import TurndownService from "turndown";
import { gfm } from "@joplin/turndown-plugin-gfm";

let service = null;

function getService() {
  if (service) return service;
  service = new TurndownService({
    headingStyle: "atx",
    bulletListMarker: "-",
    codeBlockStyle: "fenced",
    emDelimiter: "*",
    strongDelimiter: "**",
    linkStyle: "inlined",
  });
  service.use(gfm);

  // Drop markup that never belongs in a note.
  service.remove(["head", "style", "script", "title", "meta", "link"]);

  // Inline images (cid:) and tracking pixels cannot be resolved outside Outlook: keep only meaningful alt text.
  service.addRule("emailImages", {
    filter: "img",
    replacement: (_content, node) => {
      const src = node.getAttribute("src") || "";
      const alt = (node.getAttribute("alt") || "").trim();
      const width = parseInt(node.getAttribute("width") || "0", 10);
      if (width > 0 && width <= 2) return "";
      if (/^https?:/i.test(src)) return `![${alt}](${src})`;
      return alt ? `[image: ${alt}]` : "";
    },
  });

  return service;
}

/** Converts HTML to tidy Markdown. */
export function htmlToMarkdown(html) {
  const cleaned = String(html || "")
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<\/?o:p>/gi, "");
  return getService()
    .turndown(cleaned)
    .replace(/\u00a0/g, " ")
    .replace(/[ \t]+$/gm, "")
    .replace(/^(\s*)([-*]|\d+\.) {2,}/gm, "$1$2 ")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

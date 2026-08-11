/**
 * Model output is markdown, and connector output inside it is untrusted
 * (CONN-4), so everything is parsed then sanitized before it touches the DOM.
 */
import DOMPurify from "dompurify";
import { marked } from "marked";

marked.setOptions({ gfm: true, breaks: true });

// Links open in the user's browser, not inside the task pane webview.
DOMPurify.addHook("afterSanitizeAttributes", (node) => {
  if (node.tagName === "A") {
    node.setAttribute("target", "_blank");
    node.setAttribute("rel", "noopener noreferrer");
  }
});

const ALLOWED_TAGS = [
  "p", "br", "strong", "em", "del", "code", "pre", "blockquote",
  "ul", "ol", "li", "h1", "h2", "h3", "h4", "h5", "h6",
  "a", "hr", "table", "thead", "tbody", "tr", "th", "td",
];

export function renderMarkdown(source: string): string {
  const html = marked.parse(source, { async: false });
  return DOMPurify.sanitize(html, {
    ALLOWED_TAGS,
    ALLOWED_ATTR: ["href", "title", "target", "rel"],
    ALLOW_DATA_ATTR: false,
  });
}

/** Sets markdown on a node. Kept in one place so nothing else calls innerHTML. */
export function setMarkdown(node: Element, source: string): void {
  node.innerHTML = renderMarkdown(source);
}

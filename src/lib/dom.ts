/**
 * The whole component layer, such as it is. UI-7 rules out a framework, so
 * this file is the only abstraction over the DOM that the UI is allowed to
 * grow: an element factory and an event helper.
 */

type Attrs = Record<string, string | number | boolean | null | undefined | EventListener>;
export type Child = Node | string | number | null | undefined | false;

export function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs: Attrs = {},
  ...children: Child[]
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v === null || v === undefined || v === false) continue;
    if (k.startsWith("on") && typeof v === "function") {
      node.addEventListener(k.slice(2).toLowerCase(), v as EventListener);
    } else if (k === "class") {
      node.className = String(v);
    } else if (k === "text") {
      node.textContent = String(v);
    } else if (k === "html") {
      // Callers are responsible for having sanitized this. Only markdown.ts
      // and the token-cost readout use it.
      node.innerHTML = String(v);
    } else if (v === true) {
      node.setAttribute(k, "");
    } else {
      node.setAttribute(k, String(v));
    }
  }
  append(node, children);
  return node;
}

export function append(parent: Node, children: Child[]): void {
  for (const c of children) {
    if (c === null || c === undefined || c === false) continue;
    parent.appendChild(typeof c === "object" ? c : document.createTextNode(String(c)));
  }
}

export function clear(node: Element): void {
  while (node.firstChild) node.removeChild(node.firstChild);
}

export function qs<T extends Element = HTMLElement>(sel: string, root: ParentNode = document): T {
  const found = root.querySelector<T>(sel);
  if (!found) throw new Error(`missing element: ${sel}`);
  return found;
}

/** SVG icons, inlined so the pane makes no extra requests. 16px grid. */
export function icon(path: string, size = 16): SVGElement {
  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 16 16");
  svg.setAttribute("width", String(size));
  svg.setAttribute("height", String(size));
  svg.setAttribute("fill", "none");
  svg.setAttribute("aria-hidden", "true");
  const p = document.createElementNS("http://www.w3.org/2000/svg", "path");
  p.setAttribute("d", path);
  p.setAttribute("stroke", "currentColor");
  p.setAttribute("stroke-width", "1.4");
  p.setAttribute("stroke-linecap", "round");
  p.setAttribute("stroke-linejoin", "round");
  svg.appendChild(p);
  return svg;
}

export const ICONS = {
  send: "M2 8h12M9 3l5 5-5 5",
  stop: "M4.5 4.5h7v7h-7z",
  mic: "M8 2.5a1.8 1.8 0 0 1 1.8 1.8v3.4a1.8 1.8 0 1 1-3.6 0V4.3A1.8 1.8 0 0 1 8 2.5ZM3.8 7.4a4.2 4.2 0 0 0 8.4 0M8 11.9v2.1",
  attach: "M9.5 3.2 4.9 7.8a2.3 2.3 0 0 0 3.3 3.3l4.6-4.6a3.6 3.6 0 0 0-5.1-5.1L3.1 6.1",
  settings: "M8 10a2 2 0 1 0 0-4 2 2 0 0 0 0 4Zm5.4-2a5.4 5.4 0 0 0-.1-1l1.2-.9-1.3-2.2-1.4.5a5.4 5.4 0 0 0-1.7-1L9.9 2H7.3l-.2 1.4a5.4 5.4 0 0 0-1.7 1l-1.4-.5-1.3 2.2 1.2.9a5.4 5.4 0 0 0 0 2l-1.2.9 1.3 2.2 1.4-.5a5.4 5.4 0 0 0 1.7 1l.2 1.4h2.6l.2-1.4a5.4 5.4 0 0 0 1.7-1l1.4.5 1.3-2.2-1.2-.9c.05-.33.08-.66.08-1Z",
  history: "M8 4v4l2.5 1.5M2.6 8a5.4 5.4 0 1 0 1.6-3.8M2.5 2.5V5H5",
  back: "M10 3 5 8l5 5",
  plus: "M8 3v10M3 8h10",
  chevron: "M6 4l4 4-4 4",
  chevronDown: "M4 6l4 4 4-4",
  doubleChevron: "M3 4l4 4-4 4M9 4l4 4-4 4",
  trash: "M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 9h5.8l.6-9",
  check: "M3.5 8.5 6.5 11.5 12.5 4.5",
  x: "M4 4l8 8M12 4l-8 8",
  revert: "M3 8a5 5 0 1 0 1.5-3.5M3 2v3h3",
  slides: "M2.5 3.5h11v7h-11zM6 13h4",
  skill: "M8 2 9.6 5.9 14 6.3l-3.3 2.9 1 4.3L8 11.3 4.3 13.5l1-4.3L2 6.3l4.4-.4z",
  plug: "M6 2v4M10 2v4M4.5 6h7v2.5a3.5 3.5 0 0 1-7 0zM8 12v2",
} as const;

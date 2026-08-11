/**
 * Open XML plumbing shared by the template reader (CTX-1) and the chart
 * composer (TOOL-3). Reading uses the platform DOMParser; writing is string
 * concatenation, because generated parts are small, fixed-shape, and easier to
 * review as literal XML than as a builder API.
 */
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";

export const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  s: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
} as const;

export const EMU_PER_POINT = 12700;
export const EMU_PER_INCH = 914400;

export const emuToPt = (emu: number): number => emu / EMU_PER_POINT;
export const ptToEmu = (pt: number): number => Math.round(pt * EMU_PER_POINT);

export type Package = Record<string, Uint8Array>;

export function unzip(bytes: Uint8Array): Package {
  return unzipSync(bytes);
}

export function zip(files: Record<string, Uint8Array | string>): Uint8Array {
  const out: Record<string, Uint8Array> = {};
  for (const [name, data] of Object.entries(files)) {
    out[name] = typeof data === "string" ? strToU8(data) : data;
  }
  return zipSync(out, { level: 6 });
}

export function textOf(pkg: Package, path: string): string | null {
  const part = pkg[path];
  return part ? strFromU8(part) : null;
}

export function parseXml(text: string): Document {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  const err = doc.querySelector("parsererror");
  if (err) throw new Error(`malformed XML: ${err.textContent?.slice(0, 200)}`);
  return doc;
}

/** Namespace-agnostic descendant lookup — prefixes vary between producers. */
export function tags(root: Element | Document, localName: string): Element[] {
  return Array.from(root.getElementsByTagName("*")).filter((e) => e.localName === localName);
}

export function tag(root: Element | Document, localName: string): Element | null {
  for (const e of Array.from(root.getElementsByTagName("*"))) {
    if (e.localName === localName) return e;
  }
  return null;
}

/** Direct children only, so a placeholder's own xfrm is not confused with a child's. */
export function childTag(root: Element, localName: string): Element | null {
  for (const child of Array.from(root.children)) {
    if (child.localName === localName) return child;
  }
  return null;
}

export function attr(node: Element | null, name: string): string | null {
  if (!node) return null;
  // Attributes may or may not carry a namespace prefix depending on the part.
  return node.getAttribute(name) ?? node.getAttributeNS(NS.r, name.replace(/^r:/, "")) ?? null;
}

export function num(node: Element | null, name: string, fallback = 0): number {
  const v = attr(node, name);
  const n = v === null ? NaN : Number(v);
  return Number.isFinite(n) ? n : fallback;
}

/** Escapes text for an XML text node or a double-quoted attribute value. */
export function xesc(s: string): string {
  return String(s).replace(/[&<>"']/g, (ch) => {
    switch (ch) {
      case "&":
        return "&amp;";
      case "<":
        return "&lt;";
      case ">":
        return "&gt;";
      case '"':
        return "&quot;";
      default:
        return "&apos;";
    }
  });
}

export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** Spreadsheet column letters: 1 -> A, 27 -> AA. */
export function colLetter(index1: number): string {
  let n = index1;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/**
 * Resolves a relationship target against the part that declared it, e.g.
 * ("ppt/slides/slide1.xml", "../slideLayouts/slideLayout2.xml")
 *   -> "ppt/slideLayouts/slideLayout2.xml"
 */
export function resolvePath(fromPart: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const base = fromPart.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "." || seg === "") continue;
    if (seg === "..") base.pop();
    else base.push(seg);
  }
  return base.join("/");
}

export interface Relationship {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

/** Reads the .rels sidecar for a part. Returns [] when there is none. */
export function readRels(pkg: Package, partPath: string): Relationship[] {
  const segs = partPath.split("/");
  const relsPath = [...segs.slice(0, -1), "_rels", segs[segs.length - 1] + ".rels"].join("/");
  const xml = textOf(pkg, relsPath);
  if (!xml) return [];
  return tags(parseXml(xml), "Relationship").map((r) => ({
    id: r.getAttribute("Id") ?? "",
    type: r.getAttribute("Type") ?? "",
    target: r.getAttribute("Target") ?? "",
    targetMode: r.getAttribute("TargetMode") ?? undefined,
  }));
}

export function relsXml(rels: Array<{ id: string; type: string; target: string }>): string {
  return (
    XML_DECL +
    `<Relationships xmlns="${NS.rel}">` +
    rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${xesc(r.target)}"/>`).join("") +
    `</Relationships>`
  );
}

export const REL_TYPE = {
  officeDocument: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
  slideMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
  slideLayout: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
  slide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
  notesSlide: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
  notesMaster: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster",
  theme: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
  presProps: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps",
  chart: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
  package: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
} as const;

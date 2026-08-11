/**
 * Template catalog (CTX-1, CTX-2).
 *
 * Two sources, deliberately:
 *
 *  1. The live API gives authoritative layout ids and names. `slides.add`
 *     needs the id, and only the host can supply it. This always works on
 *     PowerPointApi 1.3+.
 *  2. getFileAsync(Compressed) gives everything the API does not expose:
 *     placeholder names, types and geometry, theme fonts, the colour scheme,
 *     and the real slide size. This is slow on the web and outright fails in
 *     some builds, so it is strictly enrichment. Losing it costs placeholder
 *     geometry, not the ability to build a deck.
 *
 * The result is cached per document and only rebuilt when the deck's layout
 * fingerprint changes — never per turn.
 */
import { idb } from "../lib/idb.ts";
import { attr, childTag, emuToPt, num, parseXml, readRels, resolvePath, tag, tags, textOf, unzip } from "../lib/ooxml.ts";
import type { Package } from "../lib/ooxml.ts";
import type { SlideSize } from "./doc.ts";
import { documentKey, slideSize } from "./doc.ts";

export interface PlaceholderInfo {
  /** Shape name from the layout, e.g. "Title 1". */
  name: string;
  /** OOXML placeholder type: title, ctrTitle, body, subTitle, pic, tbl, chart, sldNum, ftr, dt. */
  type: string;
  idx: number | null;
  left: number | null;
  top: number | null;
  width: number | null;
  height: number | null;
}

export interface LayoutInfo {
  /** Host layout id — the value slides.add({ layoutId }) expects. */
  id: string | null;
  name: string;
  masterName: string;
  placeholders: PlaceholderInfo[];
}

export interface ThemeInfo {
  name: string;
  majorFont: string;
  minorFont: string;
  /** Scheme name -> hex, e.g. { accent1: "4472C4" }. */
  colors: Record<string, string>;
}

export interface TemplateCatalog {
  layouts: LayoutInfo[];
  theme: ThemeInfo | null;
  slideSize: SlideSize;
  /** Why the OOXML pass did not run, if it did not. Shown in the UI. */
  ooxmlError: string | null;
  fingerprint: string;
  builtAt: number;
}

const MAX_FILE_BYTES = 60 * 1024 * 1024;
const SLICE_SIZE = 65536;
const FILE_TIMEOUT_MS = 45000;

/**
 * Pulls the live .pptx out of the host. This is the slow path: a 20 MB deck on
 * Office for the web is tens of seconds of slice round-trips.
 */
export function getPresentationBytes(): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(
      () => reject(new Error("Reading the presentation timed out. The deck may be too large for this platform.")),
      FILE_TIMEOUT_MS
    );
    const done = (fn: () => void) => {
      clearTimeout(timer);
      fn();
    };

    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: SLICE_SIZE }, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        return done(() => reject(new Error(result.error?.message ?? "getFileAsync failed")));
      }
      const file = result.value;
      if (file.size > MAX_FILE_BYTES) {
        file.closeAsync(() => undefined);
        return done(() => reject(new Error(`Presentation is ${Math.round(file.size / 1e6)} MB — too large to scan.`)));
      }

      const out = new Uint8Array(file.size);
      let offset = 0;
      let index = 0;

      const next = (): void => {
        if (index >= file.sliceCount) {
          file.closeAsync(() => undefined);
          return done(() => resolve(out));
        }
        file.getSliceAsync(index++, (sliceResult) => {
          if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync(() => undefined);
            return done(() => reject(new Error(sliceResult.error?.message ?? "getSliceAsync failed")));
          }
          const data = sliceResult.value.data as number[] | Uint8Array;
          out.set(data instanceof Uint8Array ? data : Uint8Array.from(data), offset);
          offset += data.length;
          next();
        });
      };
      next();
    });
  });
}

/** Layout ids and names straight from the host — the part that must not fail. */
async function readLiveLayouts(): Promise<LayoutInfo[]> {
  return PowerPoint.run(async (context) => {
    const masters = context.presentation.slideMasters;
    masters.load("items/id,items/name,items/layouts/items/id,items/layouts/items/name");
    await context.sync();

    const out: LayoutInfo[] = [];
    for (const master of masters.items) {
      for (const layout of master.layouts.items) {
        out.push({
          id: layout.id,
          name: layout.name,
          masterName: master.name,
          placeholders: [],
        });
      }
    }
    return out;
  });
}

function parseTheme(pkg: Package, themePath: string): ThemeInfo | null {
  const xml = textOf(pkg, themePath);
  if (!xml) return null;
  const doc = parseXml(xml);
  const root = doc.documentElement;

  const fontOf = (which: "majorFont" | "minorFont"): string => {
    const scheme = tag(root, which);
    const latin = scheme ? childTag(scheme, "latin") : null;
    return attr(latin, "typeface") ?? "";
  };

  const colors: Record<string, string> = {};
  const clrScheme = tag(root, "clrScheme");
  if (clrScheme) {
    for (const slot of Array.from(clrScheme.children)) {
      const srgb = childTag(slot, "srgbClr");
      const sys = childTag(slot, "sysClr");
      const hex = attr(srgb, "val") ?? attr(sys, "lastClr");
      if (hex) colors[slot.localName] = hex.toUpperCase();
    }
  }

  return {
    name: root.getAttribute("name") ?? "Theme",
    majorFont: fontOf("majorFont"),
    minorFont: fontOf("minorFont"),
    colors,
  };
}

function parseLayoutPart(pkg: Package, path: string): { name: string; placeholders: PlaceholderInfo[] } | null {
  const xml = textOf(pkg, path);
  if (!xml) return null;
  const doc = parseXml(xml);
  const cSld = tag(doc.documentElement, "cSld");
  const name = cSld?.getAttribute("name") ?? path.split("/").pop() ?? "Layout";

  const placeholders: PlaceholderInfo[] = [];
  for (const sp of tags(doc.documentElement, "sp")) {
    const ph = tag(sp, "ph");
    if (!ph) continue;
    const cNvPr = tag(sp, "cNvPr");
    const spPr = childTag(sp, "spPr");
    const xfrm = spPr ? childTag(spPr, "xfrm") : null;
    const off = xfrm ? childTag(xfrm, "off") : null;
    const ext = xfrm ? childTag(xfrm, "ext") : null;
    const idxAttr = attr(ph, "idx");

    placeholders.push({
      name: attr(cNvPr, "name") ?? "",
      // A placeholder with no type attribute is a body placeholder.
      type: attr(ph, "type") ?? "body",
      idx: idxAttr === null ? null : Number(idxAttr),
      left: off ? Math.round(emuToPt(num(off, "x")) * 10) / 10 : null,
      top: off ? Math.round(emuToPt(num(off, "y")) * 10) / 10 : null,
      width: ext ? Math.round(emuToPt(num(ext, "cx")) * 10) / 10 : null,
      height: ext ? Math.round(emuToPt(num(ext, "cy")) * 10) / 10 : null,
    });
  }
  placeholders.sort((a, b) => (a.top ?? 0) - (b.top ?? 0) || (a.left ?? 0) - (b.left ?? 0));
  return { name, placeholders };
}

function parseSlideSize(pkg: Package): SlideSize | null {
  const xml = textOf(pkg, "ppt/presentation.xml");
  if (!xml) return null;
  const sz = tag(parseXml(xml).documentElement, "sldSz");
  if (!sz) return null;
  const w = emuToPt(num(sz, "cx"));
  const h = emuToPt(num(sz, "cy"));
  return w > 0 && h > 0 ? { widthPt: w, heightPt: h } : null;
}

/** Walks presentation -> masters -> layouts so layout names line up with the host's. */
function enrichFromPackage(pkg: Package, layouts: LayoutInfo[]): { theme: ThemeInfo | null; size: SlideSize | null } {
  const presRels = readRels(pkg, "ppt/presentation.xml");
  const masterPaths = presRels
    .filter((r) => r.type.endsWith("/slideMaster"))
    .map((r) => resolvePath("ppt/presentation.xml", r.target));

  let theme: ThemeInfo | null = null;
  const byName = new Map<string, LayoutInfo[]>();
  for (const l of layouts) {
    const list = byName.get(l.name) ?? [];
    list.push(l);
    byName.set(l.name, list);
  }

  for (const masterPath of masterPaths) {
    const rels = readRels(pkg, masterPath);
    if (!theme) {
      const themeRel = rels.find((r) => r.type.endsWith("/theme"));
      if (themeRel) theme = parseTheme(pkg, resolvePath(masterPath, themeRel.target));
    }
    for (const rel of rels.filter((r) => r.type.endsWith("/slideLayout"))) {
      const parsed = parseLayoutPart(pkg, resolvePath(masterPath, rel.target));
      if (!parsed) continue;
      // Match on name; take the first entry not yet enriched so duplicate
      // layout names across masters do not all collapse onto one record.
      const candidates = byName.get(parsed.name);
      const target = candidates?.find((c) => c.placeholders.length === 0);
      if (target) target.placeholders = parsed.placeholders;
    }
  }

  return { theme, size: parseSlideSize(pkg) };
}

function fingerprintOf(layouts: LayoutInfo[]): string {
  return layouts.map((l) => `${l.masterName}/${l.name}/${l.id ?? ""}`).join("|");
}

const cacheKey = (docKey: string) => `catalog:${docKey}`;

let inFlight: Promise<TemplateCatalog> | null = null;
let memo: { docKey: string; catalog: TemplateCatalog } | null = null;

/**
 * CTX-2: cached per document, reused across turns, rebuilt only when the deck's
 * layout set changes or the caller forces it.
 */
export async function getCatalog(opts: { force?: boolean } = {}): Promise<TemplateCatalog> {
  const docKey = await documentKey();
  if (!opts.force && memo?.docKey === docKey) return memo.catalog;
  if (inFlight && !opts.force) return inFlight;

  inFlight = (async () => {
    const layouts = await readLiveLayouts();
    const fingerprint = fingerprintOf(layouts);

    if (!opts.force) {
      const cached = await idb.get<TemplateCatalog>("kv", cacheKey(docKey));
      if (cached && cached.fingerprint === fingerprint) {
        memo = { docKey, catalog: cached };
        await slideSize(cached.slideSize);
        return cached;
      }
    }

    let theme: ThemeInfo | null = null;
    let size: SlideSize | null = null;
    let ooxmlError: string | null = null;

    try {
      const bytes = await getPresentationBytes();
      const pkg = unzip(bytes);
      const enriched = enrichFromPackage(pkg, layouts);
      theme = enriched.theme;
      size = enriched.size;
    } catch (err) {
      ooxmlError = err instanceof Error ? err.message : String(err);
      console.warn("template scan unavailable:", ooxmlError);
    }

    const catalog: TemplateCatalog = {
      layouts,
      theme,
      slideSize: size ?? (await slideSize()),
      ooxmlError,
      fingerprint,
      builtAt: Date.now(),
    };

    await slideSize(catalog.slideSize);
    memo = { docKey, catalog };
    await idb.put("kv", catalog, cacheKey(docKey)).catch(() => undefined);
    return catalog;
  })();

  try {
    return await inFlight;
  } finally {
    inFlight = null;
  }
}

export function invalidateCatalog(): void {
  memo = null;
  inFlight = null;
}

/**
 * THINK-7: this text goes in the system block, where the cache survives changes
 * to thinking parameters. Keep it compact but complete — it is the model's only
 * view of what the template offers.
 */
export function catalogPrompt(catalog: TemplateCatalog): string {
  const lines: string[] = [];
  lines.push(`Slide size: ${Math.round(catalog.slideSize.widthPt)} x ${Math.round(catalog.slideSize.heightPt)} pt.`);

  if (catalog.theme) {
    const t = catalog.theme;
    lines.push(
      `Theme "${t.name}": heading font ${t.majorFont || "unspecified"}, body font ${t.minorFont || "unspecified"}.`
    );
    const swatches = Object.entries(t.colors)
      .filter(([k]) => /^(accent[1-6]|dk1|dk2|lt1|lt2|hlink)$/.test(k))
      .map(([k, v]) => `${k}=#${v}`)
      .join(", ");
    if (swatches) lines.push(`Theme colors: ${swatches}.`);
    lines.push(
      "Use theme fonts and theme colors. Only introduce a literal hex color if the user asked for one."
    );
  }

  lines.push("", `Layouts (${catalog.layouts.length}):`);
  for (const layout of catalog.layouts) {
    const ph = layout.placeholders.length
      ? layout.placeholders
          .map((p) => {
            const geo =
              p.left !== null && p.width !== null
                ? ` @${p.left},${p.top} ${p.width}x${p.height}pt`
                : "";
            return `${p.type}${p.idx !== null ? `[${p.idx}]` : ""} "${p.name}"${geo}`;
          })
          .join("; ")
      : "placeholder details unavailable";
    lines.push(`- id=${layout.id ?? "?"} "${layout.name}" (master: ${layout.masterName}) — ${ph}`);
  }

  if (catalog.ooxmlError) {
    lines.push(
      "",
      `Placeholder geometry could not be read from this deck (${catalog.ooxmlError}). ` +
        "Populate placeholders by name and avoid absolute positioning unless the user asks."
    );
  }

  return lines.join("\n");
}

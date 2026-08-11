/**
 * HOST-2: every API above the 1.3 floor is probed, never assumed. Anything
 * unavailable degrades to a narrower capability and an honest message to the
 * model, rather than an exception mid-turn.
 */

function isSet(name: string, version: string): boolean {
  try {
    return Office.context.requirements.isSetSupported(name, version);
  } catch {
    return false;
  }
}

let cached: Capabilities | null = null;

export interface Capabilities {
  /** 1.4: addGeometricShape, addLine, addTextBox. */
  shapes: boolean;
  /** 1.5: getSelectedSlides / getSelectedShapes / getSelectedTextRangeOrNullObject. */
  selection: boolean;
  /** 1.6: hyperlinks. */
  hyperlinks: boolean;
  /** 1.8: exportAsBase64, getImageAsBase64, moveTo, slide.index, addTable, addGroup. */
  exportSlide: boolean;
  thumbnails: boolean;
  reorder: boolean;
  tables: boolean;
  groups: boolean;
  /** 1.9: table cell formatting. */
  tableFormatting: boolean;
  /** 1.10: slide background, theme colour scheme, page setup. */
  background: boolean;
  pageSetup: boolean;
  /** Preview-only APIs we opportunistically use but never require. */
  addPicture: boolean;
  slideSelectionEvent: boolean;
  /** Common API, web + Chromium only. */
  devicePermission: boolean;
  /** Office on the web has the slowest and least reliable getFileAsync. */
  platform: Office.PlatformType | null;
  isWeb: boolean;
}

export function capabilities(): Capabilities {
  if (cached) return cached;
  const has = (v: string) => isSet("PowerPointApi", v);
  const platform = (() => {
    try {
      return Office.context.platform ?? null;
    } catch {
      return null;
    }
  })();

  cached = {
    shapes: has("1.4"),
    selection: has("1.5"),
    hyperlinks: has("1.6"),
    exportSlide: has("1.8"),
    thumbnails: has("1.8"),
    reorder: has("1.8"),
    tables: has("1.8"),
    groups: has("1.8"),
    tableFormatting: has("1.9"),
    background: has("1.10"),
    pageSetup: has("1.10"),
    // Preview surfaces: probe the object graph rather than a requirement set,
    // because these ship ahead of any published set.
    addPicture: typeof (PowerPoint as unknown as { ShapeCollection?: unknown }).ShapeCollection !== "undefined",
    slideSelectionEvent: false, // resolved lazily in selection.ts by attempting registration
    devicePermission: isSet("DevicePermissionService", "1.1"),
    platform,
    isWeb: platform === Office.PlatformType.OfficeOnline,
  };
  return cached;
}

/** Human-readable summary handed to the model so it stops proposing dead ends. */
export function capabilitySummary(): string {
  const c = capabilities();
  const missing: string[] = [];
  if (!c.shapes) missing.push("adding shapes, lines, and text boxes");
  if (!c.selection) missing.push("reading the current selection");
  if (!c.exportSlide) missing.push("slide snapshots and one-click revert");
  if (!c.thumbnails) missing.push("slide thumbnails in previews");
  if (!c.reorder) missing.push("reordering slides");
  if (!c.tables) missing.push("tables");
  if (!c.groups) missing.push("grouped shapes, so diagrams are added ungrouped");
  if (!c.tableFormatting) missing.push("table cell formatting");
  return missing.length
    ? `This PowerPoint build does not support: ${missing.join("; ")}. Do not attempt those operations.`
    : "All add-in capabilities are available in this PowerPoint build.";
}

export function requireCap(ok: boolean, what: string): void {
  if (!ok) throw new Error(`${what} is not supported by this version of PowerPoint.`);
}

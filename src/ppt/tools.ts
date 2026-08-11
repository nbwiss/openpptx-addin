/**
 * The tool surface the model drives (TOOL-1, TOOL-2, TOOL-3, TOOL-6).
 *
 * Every tool declares whether it writes and whether it is destructive; the
 * agent loop uses those flags to decide what needs confirmation and what to
 * snapshot first. Tools return prose, not JSON dumps — the model reads better
 * that way, and the transcript row (UI-3) stays one line.
 */
import { bytesToBase64 } from "../lib/util.ts";
import type { TemplateCatalog } from "./catalog.ts";
import { getCatalog } from "./catalog.ts";
import { capabilities, requireCap } from "./caps.ts";
import { buildChartPptx, type ChartSpec } from "./chart.ts";
import { insertDiagram, type DiagramSpec } from "./diagram.ts";
import { readAllNotes, readSpeakerNotes, setSpeakerNotes } from "./notes.ts";
import { invalidateSlideOrder } from "./selection.ts";
import { markCreated } from "./tags.ts";

export interface ToolContext {
  turnId: string;
  catalog: TemplateCatalog | null;
  /** Slides created during this tool call, reported back for snapshot bookkeeping. */
  onSlidesCreated(ids: string[]): void;
}

export interface ToolResult {
  /** Text handed back to the model. */
  content: string;
  /** Structured payload shown when the user expands the tool row. */
  details?: unknown;
}

export interface ToolDef {
  name: string;
  description: string;
  input_schema: Record<string, unknown>;
  write: boolean;
  /** TOOL-6: always confirmed, even with auto-accept on. */
  destructive?: boolean;
  /** Slides the call will modify, resolved before the write for snapshotting. */
  affects?(input: Record<string, unknown>): Promise<string[]>;
  summarize(input: Record<string, unknown>): string;
  run(input: Record<string, unknown>, ctx: ToolContext): Promise<ToolResult>;
}

/* ------------------------------------------------------------------ helpers */

type SlideRef = number | string;

const str = (v: unknown, fallback = ""): string => (typeof v === "string" ? v : fallback);
const int = (v: unknown, fallback: number): number => (typeof v === "number" && Number.isFinite(v) ? v : fallback);
const bool = (v: unknown, fallback = false): boolean => (typeof v === "boolean" ? v : fallback);
const arr = <T>(v: unknown): T[] => (Array.isArray(v) ? (v as T[]) : []);

async function slideIds(): Promise<string[]> {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    return slides.items.map((s) => s.id);
  });
}

/** Accepts a 1-based slide number or a slide id and returns the id. */
async function resolveSlideId(ref: SlideRef | undefined): Promise<string> {
  const ids = await slideIds();
  if (ids.length === 0) throw new Error("The presentation has no slides.");
  if (ref === undefined || ref === null) return ids[0];
  if (typeof ref === "number") {
    const id = ids[ref - 1];
    if (!id) throw new Error(`Slide ${ref} does not exist — the deck has ${ids.length} slides.`);
    return id;
  }
  if (ids.includes(ref)) return ref;
  // Models sometimes pass the number as a string.
  const asNumber = Number(ref);
  if (Number.isInteger(asNumber) && ids[asNumber - 1]) return ids[asNumber - 1];
  throw new Error(`No slide with id "${ref}".`);
}

function slideRefSchema(description: string): Record<string, unknown> {
  return {
    anyOf: [{ type: "integer", minimum: 1 }, { type: "string" }],
    description,
  };
}

interface ShapeInfo {
  id: string;
  name: string;
  type: string;
  left: number;
  top: number;
  width: number;
  height: number;
  text: string;
}

async function describeShapes(slideId: string): Promise<ShapeInfo[]> {
  return PowerPoint.run(async (context) => {
    const slide = context.presentation.slides.getItem(slideId);
    slide.shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
    await context.sync();

    const texts = slide.shapes.items.map((shape) => {
      try {
        const range = shape.textFrame.textRange;
        range.load("text");
        return range;
      } catch {
        return null;
      }
    });
    // Shapes without a text frame throw on sync; tolerate that in one pass.
    try {
      await context.sync();
    } catch {
      /* some shapes have no text frame */
    }

    return slide.shapes.items.map((shape, i) => ({
      id: shape.id,
      name: shape.name ?? "",
      type: String(shape.type ?? "unknown"),
      left: Math.round((shape.left ?? 0) * 10) / 10,
      top: Math.round((shape.top ?? 0) * 10) / 10,
      width: Math.round((shape.width ?? 0) * 10) / 10,
      height: Math.round((shape.height ?? 0) * 10) / 10,
      text: (() => {
        try {
          return texts[i]?.text ?? "";
        } catch {
          return "";
        }
      })(),
    }));
  });
}

function shapeLine(s: ShapeInfo): string {
  const text = s.text ? ` — "${s.text.replace(/\s+/g, " ").trim().slice(0, 120)}"` : "";
  return `  [${s.id}] ${s.name || s.type} (${s.type}) @${s.left},${s.top} ${s.width}x${s.height}pt${text}`;
}

/** Best-effort placeholder match: exact name, then substring, then ordinal. */
function pickShape(shapes: ShapeInfo[], target: string): ShapeInfo | undefined {
  const wanted = target.trim().toLowerCase();
  return (
    shapes.find((s) => s.id === target) ??
    shapes.find((s) => s.name.toLowerCase() === wanted) ??
    shapes.find((s) => s.name.toLowerCase().includes(wanted)) ??
    (/^\d+$/.test(wanted) ? shapes[Number(wanted) - 1] : undefined)
  );
}

async function catalogOf(ctx: ToolContext): Promise<TemplateCatalog | null> {
  if (ctx.catalog) return ctx.catalog;
  try {
    return await getCatalog();
  } catch {
    return null;
  }
}

/* -------------------------------------------------------------- read tools */

const getDeckOutline: ToolDef = {
  name: "get_deck_outline",
  description:
    "List every slide in the deck with its number, id, layout, title text and shape count. Start here before making changes so you know what already exists.",
  write: false,
  input_schema: {
    type: "object",
    properties: {
      include_notes: { type: "boolean", description: "Also return speaker notes. Slower — it reads the whole file." },
    },
  },
  summarize: () => "Read the deck outline",
  async run(input) {
    const notes = bool(input.include_notes) ? await readAllNotes().catch(() => new Map<number, string>()) : null;

    const rows = await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items/id,items/layout/name");
      await context.sync();

      const shapeSets = slides.items.map((s) => {
        s.shapes.load("items/id,items/name");
        return s.shapes;
      });
      await context.sync();

      const titleRanges = shapeSets.map((shapes) => {
        const title =
          shapes.items.find((sh) => /title/i.test(sh.name ?? "")) ?? shapes.items[0];
        if (!title) return null;
        const range = title.textFrame.textRange;
        range.load("text");
        return range;
      });
      try {
        await context.sync();
      } catch {
        /* a slide whose first shape has no text frame */
      }

      return slides.items.map((slide, i) => ({
        number: i + 1,
        id: slide.id,
        layout: slide.layout?.name ?? "unknown",
        shapes: shapeSets[i].items.length,
        title: (() => {
          try {
            return titleRanges[i]?.text?.split("\n")[0]?.trim() ?? "";
          } catch {
            return "";
          }
        })(),
      }));
    });

    if (rows.length === 0) return { content: "The presentation is empty — it has no slides." };

    const lines = rows.map((r) => {
      const note = notes?.get(r.number);
      return (
        `${r.number}. [${r.id}] layout "${r.layout}", ${r.shapes} shapes` +
        (r.title ? ` — "${r.title}"` : "") +
        (note ? `\n   notes: ${note.replace(/\s+/g, " ").slice(0, 300)}` : "")
      );
    });
    return { content: `${rows.length} slides:\n${lines.join("\n")}`, details: rows };
  },
};

const getSlide: ToolDef = {
  name: "get_slide",
  description:
    "Read one slide in full: every shape with its id, name, type, position, size and text. Use the returned shape names when setting placeholder text.",
  write: false,
  input_schema: {
    type: "object",
    properties: { slide: slideRefSchema("Slide number (1-based) or slide id.") },
    required: ["slide"],
  },
  summarize: (input) => `Read slide ${input.slide}`,
  async run(input) {
    const id = await resolveSlideId(input.slide as SlideRef);
    const shapes = await describeShapes(id);
    const layout = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(id);
      slide.load("layout/name");
      await context.sync();
      return slide.layout?.name ?? "unknown";
    });
    return {
      content:
        `Slide [${id}], layout "${layout}", ${shapes.length} shapes:\n` +
        (shapes.length ? shapes.map(shapeLine).join("\n") : "  (no shapes)"),
      details: shapes,
    };
  },
};

const getShapeTree: ToolDef = {
  name: "get_shape_tree",
  description: "Positions and sizes of every shape on a slide, in points, without their text. Use before repositioning anything.",
  write: false,
  input_schema: {
    type: "object",
    properties: { slide: slideRefSchema("Slide number (1-based) or slide id.") },
    required: ["slide"],
  },
  summarize: (input) => `Read shape positions on slide ${input.slide}`,
  async run(input) {
    const id = await resolveSlideId(input.slide as SlideRef);
    const shapes = await describeShapes(id);
    const size = (await getCatalog().catch(() => null))?.slideSize;
    return {
      content:
        (size ? `Slide is ${Math.round(size.widthPt)}x${Math.round(size.heightPt)}pt.\n` : "") +
        shapes.map((s) => `  [${s.id}] ${s.name || s.type} @${s.left},${s.top} ${s.width}x${s.height}`).join("\n"),
      details: shapes,
    };
  },
};

const getSpeakerNotes: ToolDef = {
  name: "get_speaker_notes",
  description: "Read the speaker notes for one slide.",
  write: false,
  input_schema: {
    type: "object",
    properties: { slide: slideRefSchema("Slide number (1-based) or slide id.") },
    required: ["slide"],
  },
  summarize: (input) => `Read notes on slide ${input.slide}`,
  async run(input) {
    const id = await resolveSlideId(input.slide as SlideRef);
    const notes = await readSpeakerNotes(id);
    return { content: notes ? `Notes on [${id}]:\n${notes}` : `Slide [${id}] has no speaker notes.` };
  },
};

const listLayouts: ToolDef = {
  name: "list_layouts",
  description:
    "List the layouts this template offers, with their ids and placeholders. The full catalog is already in your system context; call this only to refresh it after the template changes.",
  write: false,
  input_schema: { type: "object", properties: {} },
  summarize: () => "List template layouts",
  async run(_input, ctx) {
    const catalog = await catalogOf(ctx);
    if (!catalog) return { content: "The template catalog could not be read on this platform." };
    return {
      content: catalog.layouts
        .map(
          (l) =>
            `- id=${l.id} "${l.name}" (master ${l.masterName}): ` +
            (l.placeholders.map((p) => `${p.type} "${p.name}"`).join(", ") || "placeholders unknown")
        )
        .join("\n"),
      details: catalog.layouts,
    };
  },
};

const getTheme: ToolDef = {
  name: "get_theme",
  description: "The deck's theme fonts and colour scheme.",
  write: false,
  input_schema: { type: "object", properties: {} },
  summarize: () => "Read the deck theme",
  async run(_input, ctx) {
    const catalog = await catalogOf(ctx);
    if (!catalog?.theme) {
      return { content: `Theme details are unavailable${catalog?.ooxmlError ? ` (${catalog.ooxmlError})` : ""}.` };
    }
    const t = catalog.theme;
    return {
      content:
        `Theme "${t.name}": heading ${t.majorFont}, body ${t.minorFont}.\n` +
        Object.entries(t.colors)
          .map(([k, v]) => `  ${k}: #${v}`)
          .join("\n"),
      details: t,
    };
  },
};

/* ------------------------------------------------------------- write tools */

const addSlide: ToolDef = {
  name: "add_slide",
  description:
    "Add a slide from a named layout and optionally fill its placeholders. Returns the new slide's shapes so you can set text without a second read. Prefer this over drawing text boxes — placeholders are what keeps a deck on template.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      layout: { type: "string", description: "Layout name or layout id from the catalog." },
      after_slide: slideRefSchema("Insert after this slide. Omit to append at the end."),
      placeholders: {
        type: "object",
        description:
          'Text keyed by placeholder name, e.g. {"Title 1": "Q3 results", "Content Placeholder 2": ["First point", "Second point"]}. Arrays become separate paragraphs.',
        additionalProperties: { anyOf: [{ type: "string" }, { type: "array", items: { type: "string" } }] },
      },
    },
    required: ["layout"],
  },
  summarize: (input) => `Add a "${str(input.layout, "?")}" slide`,
  async run(input, ctx) {
    const catalog = await catalogOf(ctx);
    const wanted = str(input.layout).trim().toLowerCase();
    const layout =
      catalog?.layouts.find((l) => l.id === input.layout) ??
      catalog?.layouts.find((l) => l.name.toLowerCase() === wanted) ??
      catalog?.layouts.find((l) => l.name.toLowerCase().includes(wanted));
    if (!layout?.id) {
      const names = catalog?.layouts.map((l) => `"${l.name}"`).join(", ") ?? "none";
      throw new Error(`No layout matching "${input.layout}". Available layouts: ${names}.`);
    }

    const before = await slideIds();
    const afterId =
      input.after_slide === undefined ? before[before.length - 1] : await resolveSlideId(input.after_slide as SlideRef);

    await PowerPoint.run(async (context) => {
      context.presentation.slides.add({ layoutId: layout.id!, slideMasterId: undefined });
      await context.sync();
    });

    let after = await slideIds();
    const newId = after.find((id) => !before.includes(id));
    if (!newId) throw new Error("The slide was not created.");

    // slides.add appends; move it into place when a position was requested.
    if (afterId && capabilities().reorder) {
      const target = after.indexOf(afterId) + 1;
      if (target !== after.indexOf(newId)) {
        await PowerPoint.run(async (context) => {
          context.presentation.slides.getItem(newId).moveTo(target);
          await context.sync();
        });
        after = await slideIds();
      }
    }

    await PowerPoint.run(async (context) => {
      markCreated(context.presentation.slides.getItem(newId), ctx.turnId, "slide");
      await context.sync();
    });

    ctx.onSlidesCreated([newId]);
    invalidateSlideOrder();

    const filled: string[] = [];
    const placeholders = (input.placeholders ?? {}) as Record<string, string | string[]>;
    if (Object.keys(placeholders).length) {
      const shapes = await describeShapes(newId);
      for (const [name, value] of Object.entries(placeholders)) {
        const shape = pickShape(shapes, name);
        if (!shape) {
          filled.push(`  ! no placeholder matching "${name}"`);
          continue;
        }
        await setShapeText(newId, shape.id, Array.isArray(value) ? value.join("\n") : String(value), ctx.turnId);
        filled.push(`  set "${shape.name}"`);
      }
    }

    const shapes = await describeShapes(newId);
    return {
      content:
        `Added slide ${after.indexOf(newId) + 1} [${newId}] using layout "${layout.name}".\n` +
        (filled.length ? filled.join("\n") + "\n" : "") +
        `Shapes on the new slide:\n${shapes.map(shapeLine).join("\n")}`,
      details: { slideId: newId, shapes },
    };
  },
};

async function setShapeText(slideId: string, shapeId: string, text: string, turnId: string): Promise<void> {
  await PowerPoint.run(async (context) => {
    const shape = context.presentation.slides.getItem(slideId).shapes.getItem(shapeId);
    shape.textFrame.textRange.text = text;
    markCreated(shape, turnId, "text");
    await context.sync();
  });
}

const setPlaceholderText: ToolDef = {
  name: "set_text",
  description:
    "Replace the text of a placeholder, text box or shape. Address it by the shape name or id from get_slide. Pass an array for bullets — each entry becomes its own paragraph and picks up the layout's list style.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      shape: { type: "string", description: "Shape name or id." },
      text: { anyOf: [{ type: "string" }, { type: "array", items: { type: "string" } }] },
    },
    required: ["slide", "shape", "text"],
  },
  summarize: (input) => `Set text on "${str(input.shape, "shape")}" (slide ${input.slide})`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const shapes = await describeShapes(slideId);
    const shape = pickShape(shapes, str(input.shape));
    if (!shape) {
      throw new Error(
        `No shape matching "${input.shape}" on that slide. Available: ${shapes.map((s) => `"${s.name}"`).join(", ")}.`
      );
    }
    const text = Array.isArray(input.text) ? (input.text as string[]).join("\n") : String(input.text ?? "");
    await setShapeText(slideId, shape.id, text, ctx.turnId);
    return { content: `Set text on "${shape.name}" [${shape.id}].` };
  },
};

const addTextBox: ToolDef = {
  name: "add_text_box",
  description:
    "Draw a free text box. Only use this when no placeholder fits — placeholders are what keep the deck on template.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      text: { type: "string" },
      left: { type: "number", description: "Points from the left edge." },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
      font_size: { type: "number" },
      bold: { type: "boolean" },
      color: { type: "string", description: "Hex colour, e.g. #1F6FEB." },
    },
    required: ["slide", "text", "left", "top", "width", "height"],
  },
  summarize: (input) => `Add a text box to slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    requireCap(capabilities().shapes, "Adding text boxes");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const id = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const shape = slide.shapes.addTextBox(str(input.text), {
        left: int(input.left, 60),
        top: int(input.top, 60),
        width: int(input.width, 300),
        height: int(input.height, 80),
      });
      const font = shape.textFrame.textRange.font;
      if (typeof input.font_size === "number") font.size = input.font_size;
      if (typeof input.bold === "boolean") font.bold = input.bold;
      if (typeof input.color === "string") font.color = input.color;
      shape.load("id");
      await context.sync();
      markCreated(shape, ctx.turnId, "textbox");
      await context.sync();
      return shape.id;
    });
    return { content: `Added text box [${id}] to slide [${slideId}].` };
  },
};

const addShape: ToolDef = {
  name: "add_shape",
  description:
    "Add a geometric shape. `geometry` takes any PowerPoint shape name such as Rectangle, RoundRectangle, Ellipse, Chevron, RightArrow, Diamond, Hexagon, Cloud, or Star5.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      geometry: { type: "string", description: "Shape name, e.g. RoundRectangle." },
      left: { type: "number" },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
      text: { type: "string" },
      fill: { type: "string", description: "Hex fill colour. Omit for the theme default." },
      outline: { type: "string", description: "Hex outline colour, or 'none'." },
    },
    required: ["slide", "geometry", "left", "top", "width", "height"],
  },
  summarize: (input) => `Add a ${str(input.geometry, "shape")} to slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    requireCap(capabilities().shapes, "Adding shapes");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const requested = str(input.geometry, "Rectangle");
    const geometry = Object.values(PowerPoint.GeometricShapeType).find(
      (g) => String(g).toLowerCase() === requested.toLowerCase()
    );
    if (!geometry) throw new Error(`Unknown shape "${requested}".`);

    const id = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const shape = slide.shapes.addGeometricShape(geometry as PowerPoint.GeometricShapeType, {
        left: int(input.left, 60),
        top: int(input.top, 60),
        width: int(input.width, 200),
        height: int(input.height, 120),
      });
      if (typeof input.fill === "string") shape.fill.setSolidColor(input.fill);
      if (input.outline === "none") shape.lineFormat.visible = false;
      else if (typeof input.outline === "string") shape.lineFormat.color = input.outline;
      if (typeof input.text === "string") {
        shape.textFrame.textRange.text = input.text;
        shape.textFrame.verticalAlignment = PowerPoint.TextVerticalAlignment.middle;
      }
      shape.load("id");
      await context.sync();
      markCreated(shape, ctx.turnId, "shape");
      await context.sync();
      return shape.id;
    });
    return { content: `Added ${requested} [${id}] to slide [${slideId}].` };
  },
};

const addLine: ToolDef = {
  name: "add_line",
  description: "Draw a line or connector between two points on a slide.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      left: { type: "number" },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
      connector: { type: "string", enum: ["Straight", "Elbow", "Curve"] },
      color: { type: "string" },
      weight: { type: "number", description: "Line weight in points." },
    },
    required: ["slide", "left", "top", "width", "height"],
  },
  summarize: (input) => `Add a line to slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    requireCap(capabilities().shapes, "Adding lines");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const id = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const shape = slide.shapes.addLine(str(input.connector, "Straight") as "Straight" | "Elbow" | "Curve", {
        left: int(input.left, 0),
        top: int(input.top, 0),
        width: int(input.width, 100),
        height: int(input.height, 0),
      });
      if (typeof input.color === "string") shape.lineFormat.color = input.color;
      if (typeof input.weight === "number") shape.lineFormat.weight = input.weight;
      shape.load("id");
      await context.sync();
      markCreated(shape, ctx.turnId, "line");
      await context.sync();
      return shape.id;
    });
    return { content: `Added line [${id}] to slide [${slideId}].` };
  },
};

const addTable: ToolDef = {
  name: "add_table",
  description: "Add a table. The first row is treated as the header. Requires PowerPoint API 1.8.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      rows: {
        type: "array",
        description: "Rows of cell text, header row first.",
        items: { type: "array", items: { type: "string" } },
      },
      left: { type: "number" },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
    },
    required: ["slide", "rows"],
  },
  summarize: (input) => `Add a ${arr<string[]>(input.rows).length}-row table to slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    requireCap(capabilities().tables, "Adding tables");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const rows = arr<string[]>(input.rows).map((r) => arr<string>(r));
    if (!rows.length || !rows[0].length) throw new Error("rows must be a non-empty array of arrays.");
    const cols = Math.max(...rows.map((r) => r.length));

    const id = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const shape = slide.shapes.addTable(rows.length, cols, {
        left: int(input.left, 60),
        top: int(input.top, 140),
        width: int(input.width, 600),
        height: int(input.height, 40 * rows.length),
        values: rows.map((r) => Array.from({ length: cols }, (_, c) => r[c] ?? "")),
      } as PowerPoint.TableAddOptions);
      shape.load("id");
      await context.sync();
      markCreated(shape, ctx.turnId, "table");
      await context.sync();
      return shape.id;
    });
    return { content: `Added a ${rows.length}x${cols} table [${id}] to slide [${slideId}].` };
  },
};

const addImage: ToolDef = {
  name: "add_image",
  description:
    "Place an image on a slide from base64 data. There is no image search here — the data must come from a file the user attached or a connector result.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      base64: { type: "string", description: "Raw base64, without a data: prefix." },
      left: { type: "number" },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
      alt_text: { type: "string" },
    },
    required: ["slide", "base64"],
  },
  summarize: (input) => `Add an image to slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const data = str(input.base64).replace(/^data:[^,]+,/, "");
    const box = {
      left: int(input.left, 60),
      top: int(input.top, 120),
      width: int(input.width, 320),
      height: int(input.height, 240),
    };

    // addPicture is preview-only. setSelectedDataAsync with an Image coercion
    // is the long-standing path and works everywhere, but it targets the
    // *selected* slide, so select first.
    const viaApi = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const shapes = slide.shapes as unknown as {
        addPicture?: (b64: string, opts: Record<string, number>) => PowerPoint.Shape;
      };
      if (typeof shapes.addPicture !== "function") return null;
      const shape = shapes.addPicture(data, box);
      shape.load("id");
      await context.sync();
      if (typeof input.alt_text === "string") shape.altTextDescription = input.alt_text;
      markCreated(shape, ctx.turnId, "image");
      await context.sync();
      return shape.id;
    }).catch(() => null);

    if (viaApi) return { content: `Added image [${viaApi}] to slide [${slideId}].` };

    await PowerPoint.run(async (context) => {
      context.presentation.setSelectedSlides([slideId]);
      await context.sync();
    });
    await new Promise<void>((resolve, reject) =>
      Office.context.document.setSelectedDataAsync(
        data,
        {
          coercionType: Office.CoercionType.Image,
          imageLeft: box.left,
          imageTop: box.top,
          imageWidth: box.width,
          imageHeight: box.height,
        } as Office.SetSelectedDataOptions,
        (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error?.message ?? "insert failed")))
      )
    );
    return {
      content: `Added image to slide [${slideId}] via the document insert path; it is not tagged, so it cannot be located by a later turn.`,
    };
  },
};

const formatShape: ToolDef = {
  name: "format_shape",
  description: "Change a shape's position, size, fill, outline or font.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      shape: { type: "string", description: "Shape name or id." },
      left: { type: "number" },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
      fill: { type: "string", description: "Hex colour, or 'none'." },
      outline: { type: "string", description: "Hex colour, or 'none'." },
      font_size: { type: "number" },
      font_color: { type: "string" },
      font_name: { type: "string" },
      bold: { type: "boolean" },
      italic: { type: "boolean" },
    },
    required: ["slide", "shape"],
  },
  summarize: (input) => `Format "${str(input.shape, "shape")}" on slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const shapes = await describeShapes(slideId);
    const target = pickShape(shapes, str(input.shape));
    if (!target) throw new Error(`No shape matching "${input.shape}" on that slide.`);

    await PowerPoint.run(async (context) => {
      const shape = context.presentation.slides.getItem(slideId).shapes.getItem(target.id);
      if (typeof input.left === "number") shape.left = input.left;
      if (typeof input.top === "number") shape.top = input.top;
      if (typeof input.width === "number") shape.width = input.width;
      if (typeof input.height === "number") shape.height = input.height;
      if (input.fill === "none") shape.fill.clear();
      else if (typeof input.fill === "string") shape.fill.setSolidColor(input.fill);
      if (input.outline === "none") shape.lineFormat.visible = false;
      else if (typeof input.outline === "string") {
        shape.lineFormat.visible = true;
        shape.lineFormat.color = input.outline;
      }
      const font = shape.textFrame.textRange.font;
      if (typeof input.font_size === "number") font.size = input.font_size;
      if (typeof input.font_color === "string") font.color = input.font_color;
      if (typeof input.font_name === "string") font.name = input.font_name;
      if (typeof input.bold === "boolean") font.bold = input.bold;
      if (typeof input.italic === "boolean") font.italic = input.italic;
      await context.sync();
    });
    return { content: `Formatted "${target.name}" [${target.id}].` };
  },
};

const setNotes: ToolDef = {
  name: "set_speaker_notes",
  description:
    "Replace the speaker notes on a slide. PowerPoint exposes no notes API, so this rebuilds the slide from its own file: the slide's id and its shapes' ids change. Read the slide again afterwards before touching it, and set notes last when you are also editing content.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      notes: { type: "string" },
    },
    required: ["slide", "notes"],
  },
  summarize: (input) => `Set speaker notes on slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const newId = await setSpeakerNotes(slideId, str(input.notes));
    return { content: `Set speaker notes. The slide was rebuilt and its id is now [${newId}] (was [${slideId}]).` };
  },
};

const deleteSlide: ToolDef = {
  name: "delete_slide",
  description: "Delete a slide. Destructive — the user is always asked first.",
  write: true,
  destructive: true,
  input_schema: {
    type: "object",
    properties: { slide: slideRefSchema("Slide number (1-based) or slide id.") },
    required: ["slide"],
  },
  summarize: (input) => `Delete slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    await PowerPoint.run(async (context) => {
      context.presentation.slides.getItem(slideId).delete();
      await context.sync();
    });
    invalidateSlideOrder();
    return { content: `Deleted slide [${slideId}].` };
  },
};

const duplicateSlide: ToolDef = {
  name: "duplicate_slide",
  description: "Duplicate a slide, placing the copy directly after the original.",
  write: true,
  input_schema: {
    type: "object",
    properties: { slide: slideRefSchema("Slide number (1-based) or slide id.") },
    required: ["slide"],
  },
  summarize: (input) => `Duplicate slide ${input.slide}`,
  async run(input, ctx) {
    requireCap(capabilities().exportSlide, "Duplicating slides");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const before = await slideIds();

    const b64 = await PowerPoint.run(async (context) => {
      const data = context.presentation.slides.getItem(slideId).exportAsBase64();
      await context.sync();
      return data.value;
    });
    await PowerPoint.run(async (context) => {
      context.presentation.insertSlidesFromBase64(b64, {
        formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
        targetSlideId: slideId,
      });
      await context.sync();
    });

    const after = await slideIds();
    const newId = after.find((id) => !before.includes(id));
    if (newId) {
      ctx.onSlidesCreated([newId]);
      await PowerPoint.run(async (context) => {
        markCreated(context.presentation.slides.getItem(newId), ctx.turnId, "slide");
        await context.sync();
      });
    }
    invalidateSlideOrder();
    return { content: `Duplicated slide [${slideId}] as [${newId ?? "?"}] at position ${after.indexOf(newId ?? "") + 1}.` };
  },
};

const reorderSlide: ToolDef = {
  name: "move_slide",
  description: "Move a slide to a different position in the deck.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      to_position: { type: "integer", minimum: 1, description: "New 1-based position." },
    },
    required: ["slide", "to_position"],
  },
  summarize: (input) => `Move slide ${input.slide} to position ${input.to_position}`,
  async run(input) {
    requireCap(capabilities().reorder, "Reordering slides");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const target = int(input.to_position, 1) - 1;
    await PowerPoint.run(async (context) => {
      context.presentation.slides.getItem(slideId).moveTo(target);
      await context.sync();
    });
    invalidateSlideOrder();
    return { content: `Moved slide [${slideId}] to position ${target + 1}.` };
  },
};

const deleteShape: ToolDef = {
  name: "delete_shape",
  description: "Delete a shape from a slide. Destructive — the user is always asked first.",
  write: true,
  destructive: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      shape: { type: "string", description: "Shape name or id." },
    },
    required: ["slide", "shape"],
  },
  summarize: (input) => `Delete "${str(input.shape, "shape")}" from slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const shapes = await describeShapes(slideId);
    const target = pickShape(shapes, str(input.shape));
    if (!target) throw new Error(`No shape matching "${input.shape}" on that slide.`);
    await PowerPoint.run(async (context) => {
      context.presentation.slides.getItem(slideId).shapes.getItem(target.id).delete();
      await context.sync();
    });
    return { content: `Deleted "${target.name}" [${target.id}].` };
  },
};

const selectTarget: ToolDef = {
  name: "select",
  description: "Move the user's view and selection to a slide, and optionally to a shape on it.",
  write: false,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      shape: { type: "string", description: "Optional shape name or id to select." },
    },
    required: ["slide"],
  },
  summarize: (input) => `Go to slide ${input.slide}`,
  async run(input) {
    requireCap(capabilities().selection, "Changing the selection");
    const slideId = await resolveSlideId(input.slide as SlideRef);
    let shapeName = "";
    if (typeof input.shape === "string") {
      const shapes = await describeShapes(slideId);
      const target = pickShape(shapes, input.shape);
      if (target) {
        shapeName = target.name;
        await PowerPoint.run(async (context) => {
          context.presentation.setSelectedSlides([slideId]);
          await context.sync();
          context.presentation.slides.getItem(slideId).setSelectedShapes([target.id]);
          await context.sync();
        });
      }
    }
    if (!shapeName) {
      await PowerPoint.run(async (context) => {
        context.presentation.setSelectedSlides([slideId]);
        await context.sync();
      });
    }
    return { content: `Selected slide [${slideId}]${shapeName ? ` and shape "${shapeName}"` : ""}.` };
  },
};

const insertChart: ToolDef = {
  name: "insert_chart",
  description:
    "Create a real, editable PowerPoint chart. The chart is built as its own slide and inserted with the deck's theme — Office.js cannot add a chart to an existing slide, so this always produces a new slide. Series are coloured from the theme automatically.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      type: {
        type: "string",
        enum: ["column", "bar", "stackedColumn", "stackedBar", "line", "area", "pie", "doughnut", "scatter"],
      },
      title: { type: "string" },
      categories: {
        type: "array",
        items: { type: "string" },
        description: "Axis labels. For a scatter chart these must be numeric x values.",
      },
      series: {
        type: "array",
        items: {
          type: "object",
          properties: { name: { type: "string" }, values: { type: "array", items: { type: "number" } } },
          required: ["name", "values"],
        },
      },
      legend: { type: "boolean" },
      data_labels: { type: "boolean" },
      number_format: { type: "string", description: 'Excel format string, e.g. "#,##0" or "0.0%".' },
      after_slide: slideRefSchema("Insert after this slide. Omit to append at the end."),
      notes: { type: "string", description: "Speaker notes for the chart slide." },
    },
    required: ["type", "categories", "series"],
  },
  summarize: (input) => `Insert a ${str(input.type, "")} chart${input.title ? ` — ${str(input.title)}` : ""}`,
  async run(input, ctx) {
    const catalog = await catalogOf(ctx);
    const spec: ChartSpec = {
      type: str(input.type, "column") as ChartSpec["type"],
      title: typeof input.title === "string" ? input.title : undefined,
      categories: arr<string>(input.categories).map(String),
      series: arr<{ name: string; values: number[] }>(input.series).map((s) => ({
        name: String(s.name ?? "Series"),
        values: arr<number>(s.values).map(Number),
      })),
      legend: typeof input.legend === "boolean" ? input.legend : undefined,
      dataLabels: bool(input.data_labels),
      numberFormat: typeof input.number_format === "string" ? input.number_format : undefined,
      notes: typeof input.notes === "string" ? input.notes : undefined,
    };

    const size = catalog?.slideSize ?? { widthPt: 960, heightPt: 540 };
    const pptx = buildChartPptx(spec, size);
    const before = await slideIds();
    const afterId =
      input.after_slide === undefined ? before[before.length - 1] : await resolveSlideId(input.after_slide as SlideRef);

    await PowerPoint.run(async (context) => {
      context.presentation.insertSlidesFromBase64(bytesToBase64(pptx), {
        formatting: PowerPoint.InsertSlideFormatting.useDestinationTheme,
        ...(afterId ? { targetSlideId: afterId } : {}),
      });
      await context.sync();
    });

    const after = await slideIds();
    const newId = after.find((id) => !before.includes(id));
    if (newId) {
      ctx.onSlidesCreated([newId]);
      await PowerPoint.run(async (context) => {
        markCreated(context.presentation.slides.getItem(newId), ctx.turnId, "chart");
        await context.sync();
      });
    }
    invalidateSlideOrder();

    return {
      content:
        `Inserted a ${spec.type} chart as slide ${after.indexOf(newId ?? "") + 1} [${newId ?? "?"}] with ` +
        `${spec.series.length} series over ${spec.categories.length} categories. It is a native chart — the user can edit its data in PowerPoint.`,
      details: spec,
    };
  },
};

const insertDiagramTool: ToolDef = {
  name: "insert_diagram",
  description:
    "Draw a diagram as native grouped shapes on an existing slide, coloured from the deck theme. SmartArt is not reachable from an add-in, so this produces ordinary shapes the user can edit.",
  write: true,
  input_schema: {
    type: "object",
    properties: {
      slide: slideRefSchema("Slide number (1-based) or slide id."),
      type: {
        type: "string",
        enum: ["process", "chevron", "timeline", "cycle", "pyramid", "funnel", "matrix", "hierarchy"],
      },
      title: { type: "string" },
      items: {
        type: "array",
        maxItems: 8,
        items: {
          type: "object",
          properties: { label: { type: "string" }, detail: { type: "string" } },
          required: ["label"],
        },
      },
      left: { type: "number" },
      top: { type: "number" },
      width: { type: "number" },
      height: { type: "number" },
    },
    required: ["slide", "type", "items"],
  },
  summarize: (input) => `Draw a ${str(input.type, "")} diagram on slide ${input.slide}`,
  async affects(input) {
    return [await resolveSlideId(input.slide as SlideRef)];
  },
  async run(input, ctx) {
    const slideId = await resolveSlideId(input.slide as SlideRef);
    const catalog = await catalogOf(ctx);
    const frame =
      typeof input.left === "number" && typeof input.top === "number"
        ? {
            left: input.left,
            top: input.top,
            width: int(input.width, 600),
            height: int(input.height, 240),
          }
        : undefined;

    const spec: DiagramSpec = {
      type: str(input.type, "process") as DiagramSpec["type"],
      title: typeof input.title === "string" ? input.title : undefined,
      items: arr<{ label: string; detail?: string }>(input.items).map((i) => ({
        label: String(i.label ?? ""),
        detail: typeof i.detail === "string" ? i.detail : undefined,
      })),
      frame,
    };

    const result = await insertDiagram(slideId, spec, catalog, ctx.turnId);
    return {
      content:
        `Drew a ${spec.type} diagram with ${spec.items.length} items on slide [${slideId}]` +
        (result.grouped ? " as a single group." : " as separate shapes (grouping needs PowerPoint API 1.8).") +
        ` Shape ids: ${result.shapeIds.join(", ")}.`,
    };
  },
};

export const POWERPOINT_TOOLS: ToolDef[] = [
  getDeckOutline,
  getSlide,
  getShapeTree,
  getSpeakerNotes,
  listLayouts,
  getTheme,
  addSlide,
  setPlaceholderText,
  addTextBox,
  addShape,
  addLine,
  addTable,
  addImage,
  formatShape,
  setNotes,
  insertChart,
  insertDiagramTool,
  duplicateSlide,
  reorderSlide,
  selectTarget,
  deleteSlide,
  deleteShape,
];

export function findTool(name: string): ToolDef | undefined {
  return POWERPOINT_TOOLS.find((t) => t.name === name);
}

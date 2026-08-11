/**
 * Diagrams as grouped native shapes (TOOL-3, second half).
 *
 * SmartArt has no Office.js surface and cannot be created from a task pane, so
 * a diagram here is a laid-out set of real PowerPoint shapes that the user can
 * then edit like anything else they drew. Colours come from the deck's own
 * theme via the catalog, so a diagram matches the template rather than
 * importing a palette.
 */
import type { TemplateCatalog } from "./catalog.ts";
import { capabilities } from "./caps.ts";
import { markCreated } from "./tags.ts";

export type DiagramType =
  | "process"
  | "chevron"
  | "timeline"
  | "cycle"
  | "pyramid"
  | "funnel"
  | "matrix"
  | "hierarchy";

export interface DiagramItem {
  label: string;
  detail?: string;
}

export interface DiagramSpec {
  type: DiagramType;
  items: DiagramItem[];
  title?: string;
  frame?: { left: number; top: number; width: number; height: number };
}

interface Piece {
  geometry: PowerPoint.GeometricShapeType;
  left: number;
  top: number;
  width: number;
  height: number;
  text?: string;
  accent?: number;
  /** Renders as an unfilled label rather than a filled node. */
  plain?: boolean;
  fontSize?: number;
  bold?: boolean;
}

interface Line {
  left: number;
  top: number;
  width: number;
  height: number;
}

const G = PowerPoint.GeometricShapeType;

const FALLBACK_ACCENTS = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

function accentHex(catalog: TemplateCatalog | null, n: number): string {
  const key = `accent${(n % 6) + 1}`;
  const hex = catalog?.theme?.colors[key] ?? FALLBACK_ACCENTS[n % 6];
  return `#${hex.replace(/^#/, "")}`;
}

/** Picks readable text for a fill, so a light theme accent does not get white text. */
function textOn(hex: string): string {
  const v = hex.replace("#", "");
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(v.slice(i, i + 2), 16) / 255);
  const lin = (c: number) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const luminance = 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
  return luminance > 0.45 ? "#101418" : "#FFFFFF";
}

function fontFor(width: number, height: number, textLength: number): number {
  const area = width * height;
  const guess = Math.sqrt(area / Math.max(textLength, 8)) * 1.5;
  return Math.round(Math.max(9, Math.min(18, guess)));
}

function layout(spec: DiagramSpec, frame: { left: number; top: number; width: number; height: number }): {
  pieces: Piece[];
  lines: Line[];
} {
  const items = spec.items;
  const n = items.length;
  const pieces: Piece[] = [];
  const lines: Line[] = [];
  const label = (i: number) => (items[i].detail ? `${items[i].label}\n${items[i].detail}` : items[i].label);

  switch (spec.type) {
    case "process": {
      const gap = Math.min(24, frame.width * 0.03);
      const arrow = gap * 0.9;
      const w = (frame.width - gap * (n - 1)) / n;
      const h = Math.min(frame.height, Math.max(70, frame.height * 0.55));
      const top = frame.top + (frame.height - h) / 2;
      for (let i = 0; i < n; i++) {
        const left = frame.left + i * (w + gap);
        pieces.push({ geometry: G.roundRectangle, left, top, width: w, height: h, text: label(i), accent: i });
        if (i < n - 1) {
          pieces.push({
            geometry: G.rightArrow,
            left: left + w + (gap - arrow) / 2,
            top: top + h / 2 - arrow / 3,
            width: arrow,
            height: (arrow * 2) / 3,
            accent: 2,
          });
        }
      }
      break;
    }
    case "chevron": {
      const overlap = frame.width * 0.02;
      const w = (frame.width + overlap * (n - 1)) / n;
      const h = Math.min(frame.height, Math.max(60, frame.height * 0.5));
      const top = frame.top + (frame.height - h) / 2;
      for (let i = 0; i < n; i++) {
        pieces.push({
          geometry: i === 0 ? G.homePlate : G.chevron,
          left: frame.left + i * (w - overlap),
          top,
          width: w,
          height: h,
          text: label(i),
          accent: i,
        });
      }
      break;
    }
    case "timeline": {
      const axisY = frame.top + frame.height / 2;
      lines.push({ left: frame.left, top: axisY, width: frame.width, height: 0 });
      const step = n > 1 ? frame.width / (n - 1) : 0;
      const dot = 14;
      const boxW = Math.min(step * 0.9 || frame.width, frame.width / Math.max(n, 1));
      const boxH = Math.max(44, frame.height * 0.3);
      for (let i = 0; i < n; i++) {
        const x = frame.left + (n > 1 ? i * step : frame.width / 2);
        pieces.push({
          geometry: G.ellipse,
          left: x - dot / 2,
          top: axisY - dot / 2,
          width: dot,
          height: dot,
          accent: i,
        });
        const above = i % 2 === 0;
        pieces.push({
          geometry: G.rectangle,
          left: Math.max(frame.left, Math.min(x - boxW / 2, frame.left + frame.width - boxW)),
          top: above ? axisY - dot - boxH - 8 : axisY + dot + 8,
          width: boxW,
          height: boxH,
          text: label(i),
          plain: true,
          fontSize: 11,
        });
      }
      break;
    }
    case "cycle": {
      const size = Math.min(frame.width, frame.height);
      const cx = frame.left + frame.width / 2;
      const cy = frame.top + frame.height / 2;
      const ring = size * 0.36;
      const node = Math.min(size * 0.3, (2 * Math.PI * ring) / Math.max(n, 3) * 0.8);
      // A single large circular arrow behind the nodes reads as the cycle;
      // per-node arrows would need shape rotation, which Office.js does not
      // expose on Shape.
      pieces.push({
        geometry: G.circularArrow,
        left: cx - ring - node * 0.15,
        top: cy - ring - node * 0.15,
        width: (ring + node * 0.15) * 2,
        height: (ring + node * 0.15) * 2,
        accent: 4,
        plain: false,
      });
      for (let i = 0; i < n; i++) {
        const angle = -Math.PI / 2 + (i * 2 * Math.PI) / n;
        pieces.push({
          geometry: G.ellipse,
          left: cx + Math.cos(angle) * ring - node / 2,
          top: cy + Math.sin(angle) * ring - node / 2,
          width: node,
          height: node,
          text: label(i),
          accent: i,
        });
      }
      break;
    }
    case "pyramid": {
      const h = frame.height / n;
      for (let i = 0; i < n; i++) {
        const scale = (i + 1) / n;
        const w = frame.width * scale;
        pieces.push({
          geometry: i === 0 ? G.triangle : G.trapezoid,
          left: frame.left + (frame.width - w) / 2,
          top: frame.top + i * h,
          width: w,
          height: h * 0.94,
          text: label(i),
          accent: i,
        });
      }
      break;
    }
    case "funnel": {
      const h = frame.height / n;
      for (let i = 0; i < n; i++) {
        const scale = 1 - (i / n) * 0.62;
        const w = frame.width * scale;
        pieces.push({
          geometry: G.roundRectangle,
          left: frame.left + (frame.width - w) / 2,
          top: frame.top + i * h,
          width: w,
          height: h * 0.86,
          text: label(i),
          accent: i,
        });
      }
      break;
    }
    case "matrix": {
      const gap = 10;
      const w = (frame.width - gap) / 2;
      const h = (frame.height - gap) / 2;
      for (let i = 0; i < Math.min(n, 4); i++) {
        pieces.push({
          geometry: G.rectangle,
          left: frame.left + (i % 2) * (w + gap),
          top: frame.top + Math.floor(i / 2) * (h + gap),
          width: w,
          height: h,
          text: label(i),
          accent: i,
        });
      }
      break;
    }
    case "hierarchy": {
      const rootW = Math.min(frame.width * 0.4, 220);
      const rootH = Math.max(46, frame.height * 0.22);
      const rootLeft = frame.left + (frame.width - rootW) / 2;
      pieces.push({
        geometry: G.roundRectangle,
        left: rootLeft,
        top: frame.top,
        width: rootW,
        height: rootH,
        text: label(0),
        accent: 0,
        bold: true,
      });
      const children = items.slice(1);
      if (children.length) {
        const gap = 14;
        const cw = (frame.width - gap * (children.length - 1)) / children.length;
        const ch = Math.max(46, frame.height * 0.26);
        const ctop = frame.top + frame.height - ch;
        children.forEach((_, i) => {
          const cleft = frame.left + i * (cw + gap);
          pieces.push({
            geometry: G.roundRectangle,
            left: cleft,
            top: ctop,
            width: cw,
            height: ch,
            text: label(i + 1),
            accent: i + 1,
          });
          lines.push({
            left: Math.min(rootLeft + rootW / 2, cleft + cw / 2),
            top: frame.top + rootH,
            width: Math.abs(cleft + cw / 2 - (rootLeft + rootW / 2)),
            height: ctop - (frame.top + rootH),
          });
        });
      }
      break;
    }
  }

  return { pieces, lines };
}

export function validateDiagramSpec(spec: DiagramSpec): string | null {
  if (!spec.items?.length) return "items must contain at least one entry";
  if (spec.items.length > 8) return "diagrams are limited to 8 items — split the content across slides";
  if (spec.type === "matrix" && spec.items.length !== 4) return "a matrix needs exactly 4 items";
  if (spec.type === "hierarchy" && spec.items.length < 2) return "a hierarchy needs a root plus at least one child";
  return null;
}

/**
 * Draws the diagram on a slide and groups it. Returns the group's shape id, or
 * the ids of the individual shapes when grouping is unavailable (pre-1.8).
 */
export async function insertDiagram(
  slideId: string,
  spec: DiagramSpec,
  catalog: TemplateCatalog | null,
  turnId: string
): Promise<{ shapeIds: string[]; grouped: boolean }> {
  const invalid = validateDiagramSpec(spec);
  if (invalid) throw new Error(invalid);

  const size = catalog?.slideSize ?? { widthPt: 960, heightPt: 540 };
  const frame = spec.frame ?? {
    left: size.widthPt * 0.08,
    top: size.heightPt * 0.28,
    width: size.widthPt * 0.84,
    height: size.heightPt * 0.5,
  };
  const { pieces, lines } = layout(spec, frame);

  const ids = await PowerPoint.run(async (context) => {
    const slide = context.presentation.slides.getItem(slideId);
    const created: PowerPoint.Shape[] = [];

    for (const line of lines) {
      const shape = slide.shapes.addLine(PowerPoint.ConnectorType.straight, {
        left: line.left,
        top: line.top,
        width: Math.max(line.width, 0.5),
        height: Math.max(line.height, 0.5),
      });
      shape.lineFormat.color = accentHex(catalog, 2);
      shape.lineFormat.weight = 1.25;
      shape.name = `Diagram line`;
      created.push(shape);
    }

    for (const piece of pieces) {
      const shape = slide.shapes.addGeometricShape(piece.geometry, {
        left: piece.left,
        top: piece.top,
        width: piece.width,
        height: piece.height,
      });
      const hex = accentHex(catalog, piece.accent ?? 0);

      if (piece.plain) {
        shape.fill.clear();
        shape.lineFormat.visible = false;
      } else {
        shape.fill.setSolidColor(hex);
        shape.lineFormat.visible = false;
      }

      if (piece.text) {
        const range = shape.textFrame.textRange;
        range.text = piece.text;
        range.font.size = piece.fontSize ?? fontFor(piece.width, piece.height, piece.text.length);
        range.font.bold = piece.bold ?? false;
        range.font.color = piece.plain ? (catalog?.theme?.colors.dk1 ? `#${catalog.theme.colors.dk1}` : "#101418") : textOn(hex);
        if (catalog?.theme?.minorFont) range.font.name = catalog.theme.minorFont;
        shape.textFrame.verticalAlignment = PowerPoint.TextVerticalAlignment.middle;
        shape.textFrame.wordWrap = true;
      }

      shape.name = piece.text ? `Diagram: ${piece.text.split("\n")[0].slice(0, 40)}` : "Diagram element";
      created.push(shape);
    }

    for (const shape of created) shape.load("id");
    await context.sync();

    for (const shape of created) markCreated(shape, turnId, "diagram");
    await context.sync();

    return created.map((s) => s.id);
  });

  if (!capabilities().groups || ids.length < 2) return { shapeIds: ids, grouped: false };

  try {
    const groupId = await PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItem(slideId);
      const group = slide.shapes.addGroup(ids);
      group.load("id");
      await context.sync();
      group.name = spec.title ? `Diagram: ${spec.title}` : `Diagram: ${spec.type}`;
      markCreated(group, turnId, "diagram");
      await context.sync();
      return group.id;
    });
    return { shapeIds: [groupId], grouped: true };
  } catch (err) {
    console.warn("diagram grouping failed; leaving shapes ungrouped", err);
    return { shapeIds: ids, grouped: false };
  }
}

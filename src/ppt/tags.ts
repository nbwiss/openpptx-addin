/**
 * TOOL-4: everything the add-in creates is tagged, so a later turn can find,
 * revise, or remove its own work without guessing from position or text.
 *
 * PowerPoint.TagCollection is PowerPointApi 1.3 — the same floor the add-in
 * declares — so this path is always available. Tag keys are normalised to
 * upper case by the host; we write them that way to avoid surprises on read.
 */

export const TAG_OWNER = "OPENPPTX";
export const TAG_TURN = "OPENPPTXTURN";
export const TAG_KIND = "OPENPPTXKIND";

export type CreatedKind = "slide" | "text" | "shape" | "line" | "textbox" | "table" | "chart" | "diagram" | "image";

export interface OwnedTags {
  owner: string;
  turnId: string;
  kind: CreatedKind | string;
}

type Taggable = { tags: PowerPoint.TagCollection };

export function markCreated(target: Taggable, turnId: string, kind: CreatedKind): void {
  target.tags.add(TAG_OWNER, "1");
  target.tags.add(TAG_TURN, turnId);
  target.tags.add(TAG_KIND, kind);
}

/** Reads owner tags off a loaded tag collection. Returns null when unowned. */
export function readOwnership(tags: PowerPoint.TagCollection): OwnedTags | null {
  const items = tags.items ?? [];
  const find = (key: string) => items.find((t) => t.key?.toUpperCase() === key)?.value ?? "";
  if (!find(TAG_OWNER)) return null;
  return { owner: find(TAG_OWNER), turnId: find(TAG_TURN), kind: find(TAG_KIND) };
}

/**
 * Shapes on a slide that this add-in created, optionally narrowed to one turn.
 * Loading tags for every shape is a real cost, so callers should only reach for
 * this when the model asks to revise earlier work.
 */
export async function findOwnedShapes(
  slideId: string,
  turnId?: string
): Promise<Array<{ id: string; name: string; kind: string; turnId: string }>> {
  return PowerPoint.run(async (context) => {
    const slide = context.presentation.slides.getItem(slideId);
    slide.shapes.load("items/id,items/name,items/tags/items/key,items/tags/items/value");
    await context.sync();

    const out: Array<{ id: string; name: string; kind: string; turnId: string }> = [];
    for (const shape of slide.shapes.items) {
      const owned = readOwnership(shape.tags);
      if (!owned) continue;
      if (turnId && owned.turnId !== turnId) continue;
      out.push({ id: shape.id, name: shape.name ?? "", kind: owned.kind, turnId: owned.turnId });
    }
    return out;
  });
}

export async function findOwnedSlides(turnId?: string): Promise<Array<{ id: string; index: number; turnId: string }>> {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id,items/tags/items/key,items/tags/items/value");
    await context.sync();

    const out: Array<{ id: string; index: number; turnId: string }> = [];
    slides.items.forEach((slide, index) => {
      const owned = readOwnership(slide.tags);
      if (!owned) return;
      if (turnId && owned.turnId !== turnId) return;
      out.push({ id: slide.id, index: index + 1, turnId: owned.turnId });
    });
    return out;
  });
}

/**
 * TOOL-5: snapshot before write, revert on demand.
 *
 * The host undo stack is not usable here — an add-in's writes land as one or
 * many opaque entries, ordering across a tool loop is not guaranteed, and the
 * user may have typed between our writes. So every write captures the affected
 * slides as standalone .pptx payloads first, and revert rebuilds from those.
 *
 * Reverting re-inserts slides, which means they come back with new slide ids.
 * That is why a snapshot is single-use: once restored, the ids it recorded no
 * longer refer to anything.
 */
import { idb } from "../lib/idb.ts";
import { uid } from "../lib/util.ts";
import { capabilities } from "./caps.ts";
import { documentKey } from "./doc.ts";
import { invalidateSlideOrder } from "./selection.ts";

export interface SlideSnapshot {
  slideId: string;
  /** Zero-based position at capture time. */
  index: number;
  /** Base64 single-slide .pptx. Null when the slide did not exist yet. */
  base64: string | null;
}

export interface Snapshot {
  id: string;
  turnId: string;
  docKey: string;
  createdAt: number;
  label: string;
  slides: SlideSnapshot[];
  /** Slide ids created after capture; revert deletes these. */
  createdSlideIds: string[];
  /** PNG thumbnail of the first affected slide, before the write (UI-4). */
  thumbnail: string | null;
  status: "pending" | "applied" | "reverted" | "unavailable";
  /** Set when snapshots are impossible on this build, so the UI can say why. */
  reason?: string;
}

const MAX_SNAPSHOTS = 40;

/**
 * Captures the given slides. Pass an empty array when a write only adds slides;
 * `noteCreatedSlides` records those afterwards so revert can delete them.
 */
export async function capture(slideIds: string[], turnId: string, label: string): Promise<Snapshot> {
  const docKey = await documentKey();
  const base: Snapshot = {
    id: uid("snap_"),
    turnId,
    docKey,
    createdAt: Date.now(),
    label,
    slides: [],
    createdSlideIds: [],
    thumbnail: null,
    status: "pending",
  };

  if (!capabilities().exportSlide) {
    base.status = "unavailable";
    base.reason = "Slide export requires PowerPoint with API set 1.8. Use the host's undo instead.";
    await persist(base);
    return base;
  }

  if (slideIds.length === 0) {
    await persist(base);
    return base;
  }

  try {
    const captured = await PowerPoint.run(async (context) => {
      const all = context.presentation.slides;
      all.load("items/id");
      await context.sync();
      const order = all.items.map((s) => s.id);

      const pending = slideIds
        .filter((id) => order.includes(id))
        .map((id) => {
          const slide = context.presentation.slides.getItem(id);
          return { id, index: order.indexOf(id), data: slide.exportAsBase64() };
        });

      const first = slideIds.find((id) => order.includes(id));
      const thumb = first
        ? context.presentation.slides.getItem(first).getImageAsBase64({ width: 320 })
        : null;

      await context.sync();
      return {
        slides: pending.map((p) => ({ slideId: p.id, index: p.index, base64: p.data.value })),
        thumbnail: thumb?.value ?? null,
      };
    });
    base.slides = captured.slides;
    base.thumbnail = captured.thumbnail;
  } catch (err) {
    base.status = "unavailable";
    base.reason = err instanceof Error ? err.message : String(err);
  }

  await persist(base);
  return base;
}

export async function noteCreatedSlides(snapshotId: string, slideIds: string[]): Promise<void> {
  const snap = await idb.get<Snapshot>("snapshots", snapshotId);
  if (!snap) return;
  snap.createdSlideIds = [...new Set([...snap.createdSlideIds, ...slideIds])];
  await idb.put("snapshots", snap);
}

export async function markApplied(snapshotId: string): Promise<void> {
  const snap = await idb.get<Snapshot>("snapshots", snapshotId);
  if (!snap || snap.status === "unavailable") return;
  snap.status = "applied";
  await idb.put("snapshots", snap);
}

export function canRevert(snap: Snapshot): boolean {
  return snap.status === "applied" && (snap.slides.length > 0 || snap.createdSlideIds.length > 0);
}

/**
 * Restores the captured state: deletes anything the turn created, deletes the
 * modified slides, re-inserts their captured versions, and moves them back to
 * their original positions.
 */
export async function revert(snapshotId: string): Promise<void> {
  const snap = await idb.get<Snapshot>("snapshots", snapshotId);
  if (!snap) throw new Error("That snapshot is no longer available.");
  if (snap.status === "unavailable") throw new Error(snap.reason ?? "Revert is not available for this change.");
  if (snap.status === "reverted") throw new Error("This change has already been reverted.");

  // 1. Remove slides created by the turn, and the current versions of slides
  //    the turn modified.
  await PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    const present = new Set(slides.items.map((s) => s.id));

    for (const id of [...snap.createdSlideIds, ...snap.slides.map((s) => s.slideId)]) {
      if (present.has(id)) context.presentation.slides.getItem(id).delete();
    }
    await context.sync();
  });

  // 2. Re-insert captured slides, ascending, then restore exact positions.
  //    KeepSourceFormatting because this is a restore, not a re-theme.
  const ordered = [...snap.slides].sort((a, b) => a.index - b.index);
  for (const entry of ordered) {
    if (!entry.base64) continue;
    await PowerPoint.run(async (context) => {
      context.presentation.insertSlidesFromBase64(entry.base64!, {
        formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
      });
      await context.sync();
    });
  }

  await PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    // Inserted slides land at the front in insertion order; walk them back to
    // the positions recorded at capture time.
    for (let i = 0; i < ordered.length; i++) {
      const slide = slides.items[i];
      if (!slide) break;
      const target = Math.min(ordered[i].index, slides.items.length - 1);
      slide.moveTo(target);
    }
    await context.sync();
  });

  snap.status = "reverted";
  await idb.put("snapshots", snap);
  invalidateSlideOrder();
}

async function persist(snap: Snapshot): Promise<void> {
  await idb.put("snapshots", snap);
  await prune();
}

/** Snapshots hold whole slides; keeping every one would fill the origin quota. */
async function prune(): Promise<void> {
  const all = await idb.all<Snapshot>("snapshots");
  if (all.length <= MAX_SNAPSHOTS) return;
  all
    .sort((a, b) => b.createdAt - a.createdAt)
    .slice(MAX_SNAPSHOTS)
    .forEach((s) => void idb.delete("snapshots", s.id));
}

export function getSnapshot(id: string): Promise<Snapshot | undefined> {
  return idb.get<Snapshot>("snapshots", id);
}

/**
 * SEL-2 is written as two literal target strings. These pin them.
 */
import { strict as assert } from "node:assert";
import test from "node:test";
import { collapseRanges } from "../src/lib/util.ts";
import { describeSelection, selectionKind, selectionSignature } from "../src/ppt/selection.ts";
import type { SelectionSnapshot } from "../src/ppt/selection.ts";

function snapshot(partial: Partial<SelectionSnapshot>): SelectionSnapshot {
  return {
    slideIds: [],
    slideNumbers: [],
    shapes: [],
    textRange: null,
    takenAt: 0,
    ...partial,
  };
}

test("contiguous slide numbers collapse into a range", () => {
  assert.equal(collapseRanges([7, 8, 9]), "7-9");
  assert.equal(collapseRanges([7]), "7");
  assert.equal(collapseRanges([2, 4, 5, 6, 9]), "2, 4-6, 9");
  assert.equal(collapseRanges([9, 7, 8]), "7-9", "input order must not matter");
  assert.equal(collapseRanges([3, 3, 4]), "3-4", "duplicates collapse");
  assert.equal(collapseRanges([]), "");
});

test("a two-slide run reads as a range, not a pair", () => {
  assert.equal(collapseRanges([4, 5]), "4-5");
});

test("SEL-2 target strings", () => {
  assert.equal(
    describeSelection(snapshot({
      slideIds: ["s7"],
      slideNumbers: [7],
      shapes: [
        { id: "a", name: "Title 1", type: "geometricShape" },
        { id: "b", name: "Content Placeholder 2", type: "geometricShape" },
      ],
    })),
    "Slide 7 selected, 2 shapes"
  );

  assert.equal(
    describeSelection(snapshot({ slideIds: ["s7", "s8", "s9"], slideNumbers: [7, 8, 9] })),
    "Slides 7-9 selected"
  );
});

test("one shape is singular", () => {
  assert.equal(
    describeSelection(snapshot({
      slideNumbers: [2],
      shapes: [{ id: "a", name: "Title 1", type: "geometricShape" }],
    })),
    "Slide 2 selected, 1 shape"
  );
});

test("SEL-8: a text range reads differently from a shape selection", () => {
  const sel = snapshot({
    slideNumbers: [3],
    shapes: [{ id: "a", name: "Title 1", type: "geometricShape" }],
    textRange: { text: "  the quick   brown fox jumps over the lazy dog ", start: 0, length: 47 },
  });
  assert.equal(selectionKind(sel), "text");
  assert.equal(describeSelection(sel), "Slide 3 selected, text “the quick brown fox jumps o…”");
});

test("signatures distinguish shape and text changes the slide event cannot see", () => {
  const base = snapshot({ slideIds: ["s1"], slideNumbers: [1] });
  const withShape = snapshot({
    slideIds: ["s1"],
    slideNumbers: [1],
    shapes: [{ id: "a", name: "", type: "" }],
  });
  const withText = snapshot({
    slideIds: ["s1"],
    slideNumbers: [1],
    textRange: { text: "x", start: 4, length: 1 },
  });

  assert.notEqual(selectionSignature(base), selectionSignature(withShape));
  assert.notEqual(selectionSignature(base), selectionSignature(withText));
  assert.equal(selectionSignature(null), "");
});

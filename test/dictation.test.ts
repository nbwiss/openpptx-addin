/**
 * DICT-2, tested the way the requirement asks: inject text programmatically
 * and assert no character loss.
 *
 * The failure this guards against is not typing — it is the selection poller
 * (SEL-5) firing every 1.2 seconds while someone dictates. If any of that
 * re-rendered the composer or echoed a managed value back into the field,
 * dictation would drop characters, and it would only show up in the field.
 */
import { strict as assert } from "node:assert";
import test, { before } from "node:test";
import { JSDOM } from "jsdom";

let Composer: typeof import("../src/ui/composer.ts").Composer;

before(async () => {
  const dom = new JSDOM("<!doctype html><html><body></body></html>", { url: "https://localhost:3000" });
  const g = globalThis as unknown as Record<string, unknown>;
  g.window = dom.window;
  g.document = dom.window.document;
  // Node exposes `navigator` as a getter-only global, so it has to be replaced
  // rather than assigned.
  Object.defineProperty(globalThis, "navigator", {
    value: dom.window.navigator,
    configurable: true,
    writable: true,
  });
  g.localStorage = dom.window.localStorage;
  g.HTMLElement = dom.window.HTMLElement;
  g.CustomEvent = dom.window.CustomEvent;
  g.Event = dom.window.Event;
  g.InputEvent = dom.window.InputEvent;
  g.KeyboardEvent = dom.window.KeyboardEvent;
  g.Node = dom.window.Node;

  ({ Composer } = await import("../src/ui/composer.ts"));
});

function mount() {
  const sent: Array<{ text: string }> = [];
  const composer = new Composer({
    onSend: (payload) => sent.push({ text: payload.text }),
    onStop: () => undefined,
    onAttach: () => undefined,
    onMicStart: () => undefined,
    onMicStop: () => undefined,
    onModelChange: () => undefined,
    onEffortChange: () => undefined,
  });
  document.body.replaceChildren(composer.root);
  const input = composer.root.querySelector("textarea") as HTMLTextAreaElement;
  assert.ok(input, "the composer must expose a real textarea, not a contenteditable");
  return { composer, input, sent };
}

/** Approximates an OS dictation engine appending recognised text in place. */
function inject(input: HTMLTextAreaElement, text: string): void {
  for (const ch of text) {
    input.value += ch;
    input.selectionStart = input.selectionEnd = input.value.length;
    input.dispatchEvent(new InputEvent("input", { bubbles: true, data: ch, inputType: "insertText" }));
  }
}

const PHRASE =
  "Add a slide about second quarter logistics costs, with a column chart, and keep the bullets to five words.";

test("the input is a native textarea", () => {
  const { input } = mount();
  assert.equal(input.tagName, "TEXTAREA");
  assert.equal(input.getAttribute("contenteditable"), null);
});

test("injected text arrives intact", () => {
  const { input } = mount();
  inject(input, PHRASE);
  assert.equal(input.value, PHRASE);
  assert.equal(input.value.length, PHRASE.length);
});

test("the input node is never replaced while text is being injected", () => {
  const { composer, input } = mount();
  const identity = input;

  inject(input, "Add a slide ");
  // Everything the pane does on a timer while the user is dictating:
  composer.setSelection({
    slideIds: ["s1"],
    slideNumbers: [1],
    shapes: [{ id: "a", name: "Title 1", type: "geometricShape" }],
    textRange: null,
    takenAt: Date.now(),
  });
  composer.setModels(
    [
      {
        id: "m1",
        displayName: "Model one",
        maxInputTokens: null,
        maxOutputTokens: null,
        supportsImages: false,
        supportsTools: true,
        thinkingTypes: [],
        efforts: [],
        capabilitiesKnown: false,
        inputPricePerMTok: null,
        outputPricePerMTok: null,
      },
    ],
    "m1"
  );
  composer.setEffortOptions(["low", "medium", "high"], "medium");
  composer.setSkills([]);
  composer.setBusy(false);
  composer.setRecording("recording");
  inject(input, "about Q2 costs.");

  assert.equal(composer.root.querySelector("textarea"), identity, "the textarea was replaced mid-dictation");
  assert.equal(input.value, "Add a slide about Q2 costs.");
});

test("dismissing the selection chip does not disturb the field", () => {
  const { composer, input } = mount();
  inject(input, "Tighten these bullets");
  composer.setSelection({
    slideIds: ["s1"],
    slideNumbers: [1],
    shapes: [],
    textRange: null,
    takenAt: Date.now(),
  });
  const close = composer.root.querySelector(".chip__close") as HTMLButtonElement;
  assert.ok(close, "a selection should render a dismissible chip");
  close.click();
  assert.equal(input.value, "Tighten these bullets");
});

test("interim dictation text merges with typing instead of replacing it", () => {
  const { composer, input } = mount();
  inject(input, "Make it");
  composer.insertText("shorter and sharper");
  assert.equal(input.value, "Make it shorter and sharper");

  // No double space when the caret already follows whitespace.
  composer.insertText("please");
  assert.equal(input.value, "Make it shorter and sharper please");
});

test("insertText respects the caret rather than appending blindly", () => {
  const { composer, input } = mount();
  inject(input, "Add a chart");
  input.selectionStart = input.selectionEnd = "Add a".length;
  composer.insertText("bar");
  assert.equal(input.value, "Add a bar chart");
});

test("sending clears the field exactly once and keeps the same node", () => {
  const { composer, input, sent } = mount();
  inject(input, PHRASE);
  const send = composer.root.querySelector(".sendbtn") as HTMLButtonElement;
  send.click();

  assert.deepEqual(sent, [{ text: PHRASE }]);
  assert.equal(input.value, "");
  assert.equal(composer.root.querySelector("textarea"), input);
});

test("DICT-6: interim text is replaced in place, then committed", () => {
  const { composer, input } = mount();
  inject(input, "Add a slide about");

  composer.insertInterim("second");
  assert.equal(input.value, "Add a slide about second");
  composer.insertInterim("second quarter");
  assert.equal(input.value, "Add a slide about second quarter", "interim text must replace, not accumulate");
  composer.commitInterim("Q2 logistics costs");
  assert.equal(input.value, "Add a slide about Q2 logistics costs");

  // The next segment starts after the committed one.
  composer.insertInterim("with a chart");
  assert.equal(input.value, "Add a slide about Q2 logistics costs with a chart");
});

test("Escape discards the provisional span and leaves typing alone", () => {
  const { composer, input } = mount();
  inject(input, "Tighten the bullets");
  composer.insertInterim("and add speaker notes");
  composer.clearInterim();
  assert.equal(input.value, "Tighten the bullets ");
});

test("a final with no interim in flight still lands", () => {
  const { composer, input } = mount();
  inject(input, "Make it");
  composer.commitInterim("shorter");
  assert.equal(input.value, "Make it shorter");
});

test("Enter sends and Shift+Enter does not", () => {
  const { composer, input, sent } = mount();
  inject(input, "one");
  input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", shiftKey: true, bubbles: true, cancelable: true }));
  assert.equal(sent.length, 0);

  input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  assert.equal(sent.length, 1);
  assert.equal(sent[0].text, "one");
  void composer;
});

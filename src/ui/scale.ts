/**
 * SET-4: text size scales the whole pane, not just body copy. Everything in
 * tokens.css derives from `--scale`, so setting it here reflows layout,
 * spacing and controls together.
 */
import { clamp } from "../lib/util.ts";
import { store } from "../lib/store.ts";

const MIN = 70;
const MAX = 180;
const STEP = 10;

export function applyScale(percent: number): void {
  const clamped = clamp(Math.round(percent), MIN, MAX);
  document.documentElement.style.setProperty("--scale", String(clamped / 100));
  if (clamped !== store.settings.textScale) store.update({ textScale: clamped });
}

export function nudgeScale(direction: -1 | 0 | 1): number {
  const next = direction === 0 ? 100 : store.settings.textScale + direction * STEP;
  applyScale(next);
  return store.settings.textScale;
}

/** Ctrl/Cmd plus, minus and zero, as advertised in the settings helper text. */
export function installScaleShortcuts(onChange: (percent: number) => void): void {
  window.addEventListener("keydown", (event) => {
    if (!(event.ctrlKey || event.metaKey)) return;
    // Both the main row and the numpad, and both "+" and "=" on US layouts.
    if (event.key === "+" || event.key === "=" || event.code === "NumpadAdd") {
      event.preventDefault();
      onChange(nudgeScale(1));
    } else if (event.key === "-" || event.key === "_" || event.code === "NumpadSubtract") {
      event.preventDefault();
      onChange(nudgeScale(-1));
    } else if (event.key === "0" || event.code === "Numpad0") {
      event.preventDefault();
      onChange(nudgeScale(0));
    }
  });
}

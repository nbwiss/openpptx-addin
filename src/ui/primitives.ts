/**
 * UI-7: the primitive set. Small functions over `el`, styled entirely by the
 * token file — no component library, and nothing here holds state.
 */
import { ICONS, append, el, icon } from "../lib/dom.ts";
import type { Child } from "../lib/dom.ts";

export function section(title: string, ...children: Child[]): HTMLElement {
  return el("section", { class: "section" }, el("h2", { class: "section__title", text: title }), ...children);
}

export function help(text: string): HTMLElement {
  return el("p", { class: "section__help", text });
}

export function field(label: string, control: HTMLElement, hint?: string): HTMLElement {
  const id = control.id || `f_${Math.random().toString(36).slice(2, 8)}`;
  control.id = id;
  return el(
    "div",
    { class: "field" },
    el("label", { class: "field__label", for: id, text: label }),
    control,
    hint ? el("span", { class: "tiny", text: hint }) : null
  );
}

export function input(opts: {
  value?: string;
  placeholder?: string;
  type?: string;
  onInput?: (value: string) => void;
  onChange?: (value: string) => void;
}): HTMLInputElement {
  const node = el("input", {
    class: "input",
    type: opts.type ?? "text",
    value: opts.value ?? "",
    placeholder: opts.placeholder ?? "",
    autocomplete: "off",
    autocapitalize: "off",
    spellcheck: "false",
  });
  if (opts.onInput) node.addEventListener("input", () => opts.onInput!(node.value));
  if (opts.onChange) node.addEventListener("change", () => opts.onChange!(node.value));
  return node;
}

export function textarea(opts: {
  value?: string;
  placeholder?: string;
  rows?: number;
  onChange?: (value: string) => void;
}): HTMLTextAreaElement {
  const node = el("textarea", {
    class: "textarea",
    placeholder: opts.placeholder ?? "",
    rows: opts.rows ?? 5,
  });
  node.value = opts.value ?? "";
  if (opts.onChange) node.addEventListener("change", () => opts.onChange!(node.value));
  return node;
}

export function select<T extends string>(opts: {
  value: T;
  options: Array<{ value: T; label: string }>;
  onChange: (value: T) => void;
}): HTMLSelectElement {
  const node = el("select", { class: "select" });
  for (const option of opts.options) {
    node.appendChild(el("option", { value: option.value, text: option.label, selected: option.value === opts.value }));
  }
  node.value = opts.value;
  node.addEventListener("change", () => opts.onChange(node.value as T));
  return node;
}

export function toggle(opts: {
  label: string;
  checked: boolean;
  onChange: (checked: boolean) => void;
  describedBy?: string;
}): HTMLElement {
  const box = el("input", { type: "checkbox", checked: opts.checked });
  box.addEventListener("change", () => opts.onChange(box.checked));
  return el(
    "label",
    { class: "switch" },
    el("span", { text: opts.label }),
    box,
    el("span", { class: "switch__track", "aria-hidden": "true" })
  );
}

export function button(opts: {
  label: string;
  variant?: "primary" | "danger" | "quiet";
  onClick: () => void;
  disabled?: boolean;
  title?: string;
}): HTMLButtonElement {
  const node = el("button", {
    class: `btn${opts.variant ? ` btn--${opts.variant}` : ""}`,
    type: "button",
    text: opts.label,
    title: opts.title ?? "",
    disabled: opts.disabled ?? false,
  });
  node.addEventListener("click", opts.onClick);
  return node;
}

export function iconButton(opts: {
  path: string;
  label: string;
  onClick: () => void;
  pressed?: boolean;
  disabled?: boolean;
}): HTMLButtonElement {
  const node = el("button", {
    class: "iconbtn",
    type: "button",
    title: opts.label,
    "aria-label": opts.label,
    disabled: opts.disabled ?? false,
    ...(opts.pressed === undefined ? {} : { "aria-pressed": String(opts.pressed) }),
  });
  node.appendChild(icon(opts.path));
  node.addEventListener("click", opts.onClick);
  return node;
}

export function row(...children: Child[]): HTMLElement {
  return el("div", { class: "row" }, ...children);
}

export function rowBetween(...children: Child[]): HTMLElement {
  return el("div", { class: "row row--between" }, ...children);
}

export function listItem(opts: {
  title: string;
  meta?: string;
  onClick?: () => void;
  trailing?: Child;
}): HTMLElement {
  const content = [
    el("span", { class: "listitem__title", text: opts.title }),
    opts.meta ? el("span", { class: "listitem__meta", text: opts.meta }) : null,
  ];
  if (opts.trailing) {
    return el(
      "div",
      { class: "listitem" },
      el(
        "div",
        { class: "row" },
        opts.onClick
          ? (() => {
              const b = el("button", { class: "row__grow", type: "button", style: "text-align:left" }, ...content);
              b.addEventListener("click", opts.onClick!);
              return b;
            })()
          : el("div", { class: "row__grow" }, ...content),
        opts.trailing
      )
    );
  }
  if (!opts.onClick) return el("div", { class: "listitem" }, ...content);
  const node = el("button", { class: "listitem", type: "button" }, ...content);
  node.addEventListener("click", opts.onClick);
  return node;
}

export function warnBox(text: string, ...extra: Child[]): HTMLElement {
  return el("div", { class: "warnbox", role: "note" }, el("span", { text }), ...extra);
}

/** SET-1: a pushed panel with a back arrow and a title. Never a modal. */
export function panel(opts: { title: string; onBack: () => void; actions?: Child[] }): {
  root: HTMLElement;
  body: HTMLElement;
} {
  const body = el("div", { class: "panel__body" });
  const root = el(
    "div",
    { class: "panel", role: "region", "aria-label": opts.title },
    el(
      "header",
      { class: "topbar" },
      iconButton({ path: ICONS.back, label: "Back", onClick: opts.onBack }),
      el("h1", { class: "topbar__title", text: opts.title }),
      ...(opts.actions ?? [])
    ),
    body
  );
  return { root, body };
}

/** Collapsed-by-default disclosure. UI-3 for tool rows, THINK-8 for thinking. */
export function disclosure(opts: {
  label: string;
  status?: string;
  statusClass?: string;
  body: Child[];
  className?: string;
}): { root: HTMLElement; setLabel(text: string): void; setStatus(text: string, cls?: string): void; setBody(children: Child[]): void; open(): void } {
  const chevron = icon(ICONS.chevron);
  chevron.classList.add("disclosure__chevron");
  const label = el("span", { class: "disclosure__label", text: opts.label });
  const status = el("span", { class: `disclosure__status ${opts.statusClass ?? ""}`, text: opts.status ?? "" });
  const body = el("div", { class: "disclosure__body hidden" }, ...opts.body);

  const summary = el("button", { class: "disclosure__summary", type: "button", "aria-expanded": "false" }, chevron, label, status);
  const root = el("div", { class: `disclosure ${opts.className ?? ""}` }, summary, body);

  const setOpen = (open: boolean) => {
    body.classList.toggle("hidden", !open);
    root.classList.toggle("disclosure--open", open);
    summary.setAttribute("aria-expanded", String(open));
  };
  summary.addEventListener("click", () => setOpen(body.classList.contains("hidden")));

  return {
    root,
    setLabel: (text) => (label.textContent = text),
    setStatus: (text, cls) => {
      status.textContent = text;
      status.className = `disclosure__status ${cls ?? ""}`;
    },
    setBody: (children) => {
      body.replaceChildren();
      append(body, children);
    },
    open: () => setOpen(true),
  };
}

export function pre(text: string): HTMLElement {
  return el("pre", {}, el("code", { text }));
}

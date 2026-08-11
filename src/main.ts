/**
 * Bootstrap.
 *
 * HOST-3 puts this in a shared runtime with a long lifetime, so the module
 * stays alive while the pane is closed and agent state survives with it.
 * Nothing here contacts a network except the endpoints the user configured
 * (KEY-7).
 */
import { App } from "./ui/app.ts";
import { errorMessage } from "./lib/util.ts";

/** UI-8: match the host, then fall back to the OS preference. */
function applyOfficeTheme(): void {
  const apply = (): void => {
    try {
      const theme = Office.context.officeTheme;
      if (!theme?.bodyBackgroundColor) return;
      const hex = theme.bodyBackgroundColor.replace("#", "");
      if (hex.length < 6) return;
      const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
      const lin = (c: number) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
      const luminance = 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
      document.documentElement.setAttribute("data-office-theme", luminance < 0.4 ? "dark" : "light");
    } catch {
      // Older hosts do not expose officeTheme; prefers-color-scheme applies.
    }
  };

  apply();
  try {
    Office.context.document.settings.addHandlerAsync?.(
      Office.EventType.SettingsChanged,
      apply,
      () => undefined
    );
  } catch {
    /* not available everywhere */
  }
  // The host does not raise a theme-change event on every platform, so re-check
  // when the pane regains focus.
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") apply();
  });
}

function fail(message: string): void {
  const root = document.getElementById("root");
  if (!root) return;
  root.innerHTML = "";
  const box = document.createElement("div");
  box.className = "thread";
  const heading = document.createElement("p");
  heading.className = "strong";
  heading.textContent = "The add-in could not start.";
  const detail = document.createElement("p");
  detail.className = "muted";
  detail.textContent = message;
  box.append(heading, detail);
  root.appendChild(box);
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.PowerPoint) {
    fail(`This add-in only runs in PowerPoint (host reported: ${info.host ?? "unknown"}).`);
    return;
  }

  applyOfficeTheme();

  const root = document.getElementById("root");
  if (!root) return;

  const app = new App();
  root.replaceChildren(app.root);

  app.start().catch((err) => {
    console.error("startup failed", err);
    fail(errorMessage(err));
  });
});

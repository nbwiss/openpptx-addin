import { defineConfig } from "vite";
import { resolve } from "node:path";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);

/**
 * Office requires the task pane to be served over HTTPS, even on localhost.
 * `npm run certs` installs the Office dev certificates; we pick them up here.
 * If they are missing we fall back to plain HTTP so `npm run dev` still boots
 * for UI work outside of PowerPoint.
 */
function devCerts(): { key: Buffer; cert: Buffer } | undefined {
  try {
    const { getHttpsServerOptions } = require("office-addin-dev-certs");
    // getHttpsServerOptions is async; office-addin-dev-certs also exposes the
    // resolved paths synchronously via its defaults module.
    const { readFileSync, existsSync } = require("node:fs");
    const { homedir } = require("node:os");
    const dir = resolve(homedir(), ".office-addin-dev-certs");
    const key = resolve(dir, "localhost.key");
    const cert = resolve(dir, "localhost.crt");
    if (existsSync(key) && existsSync(cert)) {
      return { key: readFileSync(key), cert: readFileSync(cert) };
    }
    void getHttpsServerOptions;
  } catch {
    /* certs not installed */
  }
  return undefined;
}

export default defineConfig(({ command }) => ({
  // Relative base so a build can be dropped on GitHub Pages under a repo
  // subpath, an internal CDN root, or a file share without rewriting assets.
  base: command === "build" ? "./" : "/",
  root: resolve(__dirname, "src"),
  publicDir: resolve(__dirname, "public"),
  build: {
    outDir: resolve(__dirname, "dist"),
    emptyOutDir: true,
    target: "es2020",
    sourcemap: true,
    rollupOptions: {
      input: {
        taskpane: resolve(__dirname, "src/taskpane.html"),
      },
    },
  },
  server: {
    port: 3000,
    strictPort: true,
    https: devCerts(),
    headers: {
      // The pane is the only thing we serve; keep it out of frames it does not
      // belong in. Office hosts the pane in its own webview, not an iframe we
      // need to allow-list here.
      "X-Content-Type-Options": "nosniff",
    },
  },
}));

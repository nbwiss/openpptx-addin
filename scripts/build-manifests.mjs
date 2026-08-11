// Rewrites the dev manifests to a production base URL and drops them next to
// the built assets, so `dist/` is a complete, self-contained deployment.
//
//   ADDIN_BASE_URL=https://example.com/addin npm run build
//
// Defaults to the GitHub Pages URL for this repo.
import { readFileSync, writeFileSync, mkdirSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const DEV = "https://localhost:3000";
const base = (process.env.ADDIN_BASE_URL || "https://nbwiss.github.io/openpptx-addin").replace(/\/+$/, "");

mkdirSync(resolve(ROOT, "dist"), { recursive: true });

for (const name of ["manifest.xml", "manifest.json"]) {
  const src = readFileSync(resolve(ROOT, name), "utf8");
  writeFileSync(resolve(ROOT, "dist", name), src.split(DEV).join(base));
}

// GitHub Pages serves nothing from directories starting with an underscore
// unless this file exists, and Vite emits no such directories today — but a
// future asset dir rename should not silently 404.
writeFileSync(resolve(ROOT, "dist", ".nojekyll"), "");

console.log(`manifests written to dist/ with base ${base}`);

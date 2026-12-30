import path from "node:path";
import { fileURLToPath } from "node:url";
import { defineConfig } from "vite";

const here = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(here, "../..");

export default defineConfig({
  root: here,
  // Serve test/fixtures/ as static files so /deck.pptx resolves.
  publicDir: path.resolve(here, "../fixtures"),
  resolve: {
    // Exercise the built dist entry (what gets published), not src.
    alias: {
      "pptx-shot/browser": path.resolve(repoRoot, "dist/browser.js"),
    },
  },
  server: {
    fs: {
      allow: [repoRoot],
    },
  },
});

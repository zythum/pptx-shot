/**
 * Node smoke test for `pptx-shot` (dist/node.js).
 *
 * Run with: npm run test:node
 */
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { renderPptx } from "../../dist/node.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const bytes = new Uint8Array(await readFile(path.join(here, "../fixtures/deck.pptx")));
const PNG_SIGNATURE = [137, 80, 78, 71, 13, 10, 26, 10];

/* ── Per-slide ───────────────────────────────────────────────── */
const images = await renderPptx(bytes, {
  slide: "1-2",
  width: 480,
  dpr: 1,
  format: "png",
});

assert.equal(images.length, 2);
assert.equal(images[0].width, 480);
assert.equal(images[0].height, 270);
assert.deepEqual(images[0].slides, [1]);
assert.deepEqual(images[1].slides, [2]);
assert.equal(images[0].format, "png");
assert.deepEqual(Array.from(images[0].data.slice(0, 8)), PNG_SIGNATURE);

/* ── Long image ──────────────────────────────────────────────── */
const long = await renderPptx(bytes, {
  slide: "1-2",
  long: true,
  width: 480,
  dpr: 1,
  format: "jpeg",
  gap: 10,
});

assert.equal(long.length, 1);
assert.deepEqual(long[0].slides, [1, 2]);
assert.equal(long[0].width, 480);
assert.equal(long[0].height, 270 * 2 + 10);
assert.equal(long[0].format, "jpeg");

/* ── Errors surface clearly ──────────────────────────────────── */
await assert.rejects(() => renderPptx(bytes, { slide: "99" }), /out of range/);
await assert.rejects(() => renderPptx(bytes, { width: 0 }), /Invalid width/);
await assert.rejects(() => renderPptx(bytes, { format: "gif" }), /Unsupported format/);

console.log("✔ node smoke passed");

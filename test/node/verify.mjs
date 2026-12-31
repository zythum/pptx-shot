/**
 * Node smoke test for `pptx-shot` (dist/node.js).
 *
 * Run with: npm run test:node
 */
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { getPptxMetadata, getPptxMetadataFile, renderPptx } from "../../dist/node.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const fixture = path.join(here, "../fixtures/deck.pptx");
const bytes = new Uint8Array(await readFile(fixture));
const PNG_SIGNATURE = [137, 80, 78, 71, 13, 10, 26, 10];

/* ── Metadata ────────────────────────────────────────────────── */
const meta = await getPptxMetadata(bytes);

assert.equal(meta.slideCount, 8);
assert.equal(meta.slides.length, 8);
assert.equal(meta.slideWidth.emu, 12192000);
assert.equal(meta.slideWidth.pt, 960);
assert.equal(meta.slideWidth.inch, 13.333);
assert.equal(meta.slideWidth.px, 1280);
assert.equal(meta.slideHeight.emu, 6858000);
assert.equal(meta.slideHeight.pt, 540);
assert.equal(meta.slideHeight.inch, 7.5);
assert.equal(meta.slideHeight.px, 720);
assert.equal(meta.aspectRatio, 1.7778);
assert.deepEqual(
  meta.slides.map((slide) => slide.slide),
  [1, 2, 3, 4, 5, 6, 7, 8],
);
assert.deepEqual(
  meta.slides.map((slide) => slide.title),
  [
    "Getting Started with pptxgen-ts-starter",
    "Agenda",
    "Text Elements",
    "Layout & Cards",
    "Shapes",
    "Table",
    "Chart",
    "Get Started Now",
  ],
);
assert.match(meta.slides[0].notes ?? "", /\[Hook\]/);
assert.equal(meta.slides[0].hidden, false);
assert.equal(meta.slides[0].commentCount, 0);

assert.deepEqual(await getPptxMetadataFile(fixture), meta);
await assert.rejects(() => getPptxMetadata(new Uint8Array([1, 2, 3])));

/* ── Metadata: title placeholder, hidden slide, comments ─────── */
// deck-edits.pptx = deck.pptx with <p:ph type="title"/> on slide 1's 18pt
// subtitle shape (a 36pt block still exists), slide 2 hidden, 2 comments on 1.
const edits = await getPptxMetadataFile(path.join(here, "../fixtures/deck-edits.pptx"));

assert.equal(edits.slideCount, 8);
assert.equal(edits.slides[0].title, "Build PowerPoint Presentations with JSX + TypeScript");
assert.equal(edits.slides[0].commentCount, 2);
assert.equal(edits.slides[0].hidden, false);
assert.equal(edits.slides[1].title, "Agenda");
assert.equal(edits.slides[1].hidden, true);
assert.equal(edits.slides[1].commentCount, 0);
assert.equal(edits.slides[2].hidden, false);
// Everything else is untouched by the edits.
assert.deepEqual(
  edits.slides.slice(2).map((slide) => slide.title),
  ["Text Elements", "Layout & Cards", "Shapes", "Table", "Chart", "Get Started Now"],
);

/* ── Metadata: an empty deck is not an error ─────────────────── */
// deck-empty.pptx is deck.pptx with an empty <p:sldIdLst/> (0 slides).
const empty = await getPptxMetadataFile(path.join(here, "../fixtures/deck-empty.pptx"));

assert.equal(empty.slideCount, 0);
assert.deepEqual(empty.slides, []);
assert.equal(empty.slideWidth.inch, 13.333);
assert.equal(empty.slideHeight.inch, 7.5);
assert.equal(empty.aspectRatio, 1.7778);

/* ── Empty deck: [] per-slide; --long → one blank page ───────── */
const emptyBytes = new Uint8Array(await readFile(path.join(here, "../fixtures/deck-empty.pptx")));
assert.deepEqual(await renderPptx(emptyBytes, { width: 480, dpr: 1, format: "png" }), []);

const blank = await renderPptx(emptyBytes, { long: true, width: 480, dpr: 1, format: "png" });
assert.equal(blank.length, 1);
assert.deepEqual(blank[0].slides, []);
assert.equal(blank[0].width, 480);
assert.equal(blank[0].height, 270);
assert.equal(blank[0].format, "png");
assert.deepEqual(Array.from(blank[0].data.slice(0, 8)), PNG_SIGNATURE);

await assert.rejects(() => renderPptx(emptyBytes, { slide: "1" }), /out of range/);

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

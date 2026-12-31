/**
 * Unit tests for the pure metadata helpers in `dist/core.js` — no .pptx parsing,
 * so every branch of the title / notes / count logic is covered directly.
 * (test/node/verify.mjs covers the same code end-to-end against fixtures.)
 *
 * Run with: npm run test:node
 */
import assert from "node:assert/strict";
import { buildMetadata, pickTitleText } from "../../dist/core.js";

const W = 12192000; // 13.333in — 16:9 widescreen
const H = 6858000; // 7.5in

const para = (text, fontSize = null) => ({
  defFontSize: null,
  runs: [{ type: "text", text, fontSize }],
});
const body = (paragraphs, defaultFontSize = null) => ({ defaultFontSize, paragraphs });
const shape = (textBody, placeholderType = null) => ({ type: "shape", placeholderType, textBody });
const meta = (slides, extra = {}) =>
  buildMetadata({ slideWidthEmu: W, slideHeightEmu: H, slides, ...extra });

/* ── Units ───────────────────────────────────────────────────── */
{
  const m = meta([{}]);
  assert.deepEqual(m.slideWidth, { emu: W, pt: 960, inch: 13.333, cm: 33.867, px: 1280 });
  assert.deepEqual(m.slideHeight, { emu: H, pt: 540, inch: 7.5, cm: 19.05, px: 720 });
  assert.equal(m.aspectRatio, 1.7778);
  assert.equal(m.slideCount, 1);
}

/* ── Title: placeholder beats a bigger font; whitespace notes → null ── */
{
  const m = meta([
    {
      notes: "  \n\t ",
      elements: [
        shape(body([para("Big body text", 40)])),
        shape(body([para("Placeholder title", 12)]), "title"),
      ],
    },
  ]);
  assert.equal(m.slides[0].title, "Placeholder title");
  assert.equal(m.slides[0].notes, null);
  assert.equal(m.slides[0].hidden, false);
  assert.equal(m.slides[0].commentCount, 0);
}

/* ── Title: ctrTitle is a title placeholder too ──────────────── */
{
  const m = meta([
    {
      elements: [
        shape(body([para("Bigger", 44)])),
        shape(body([para("Centered title", 10)]), "ctrTitle"),
      ],
    },
  ]);
  assert.equal(m.slides[0].title, "Centered title");
}

/* ── Title: no placeholder → largest font wins; ties keep the first ── */
{
  const m = meta([
    {
      elements: [
        shape(body([para("Small", 10)])),
        shape(body([para("Tie A", 20)])),
        shape(body([para("Tie B", 20)])),
        shape(body([para("Biggest", 24)])),
      ],
    },
    {
      elements: [shape(body([para("Tie A", 20)])), shape(body([para("Tie B", 20)]))],
    },
  ]);
  assert.equal(m.slides[0].title, "Biggest");
  assert.equal(m.slides[1].title, "Tie A");
}

/* ── Title: a "subTitle" placeholder is not a title ──────────── */
{
  const m = meta([
    {
      elements: [
        shape(body([para("Subtitle", 18)]), "subTitle"),
        shape(body([para("Body wins", 28)])),
      ],
    },
  ]);
  assert.equal(m.slides[0].title, "Body wins");
}

/* ── Title: font size falls back to paragraph, then text-body default ── */
{
  const m = meta([
    {
      elements: [
        shape({
          defaultFontSize: 12,
          paragraphs: [{ defFontSize: 32, runs: [{ text: "Paragraph default" }] }],
        }),
        shape({
          defaultFontSize: 14,
          paragraphs: [{ defFontSize: null, runs: [{ text: "Body default" }] }],
        }),
      ],
    },
  ]);
  assert.equal(m.slides[0].title, "Paragraph default");
}

/* ── Title: runs concatenate without separators, whitespace collapses ── */
{
  const m = meta([
    { elements: [shape(body([{ runs: [{ text: "Hello" }, { text: "World" }] }]))] },
    {
      elements: [
        shape(body([{ runs: [{ text: "  spaced " }, { text: "   out  " }] }])),
      ],
    },
  ]);
  assert.equal(m.slides[0].title, "HelloWorld");
  assert.equal(m.slides[1].title, "spaced out");
}

/* ── Title: empty / blank slides → null; pre-resolved title is used as-is ── */
{
  const m = meta([
    {},
    { elements: [shape(body([para("   ", 40)]))] },
    { title: null, elements: [shape(body([para("Ignored", 40)]))] },
    { title: "Pre-resolved", elements: [shape(body([para("Ignored", 40)]))] },
  ]);
  assert.deepEqual(
    m.slides.map((slide) => slide.title),
    [null, null, null, "Pre-resolved"],
  );
}

/* ── Notes are kept verbatim; comments / hidden are passed through ── */
{
  const notes = "Line 1\n\n  indented  \n";
  const m = meta([
    { notes, comments: [{}, {}], hidden: true },
    { notes: "plain", comments: [] },
  ]);
  assert.equal(m.slides[0].notes, notes);
  assert.equal(m.slides[0].commentCount, 2);
  assert.equal(m.slides[0].hidden, true);
  assert.equal(m.slides[1].notes, "plain");
  assert.equal(m.slides[1].commentCount, 0);
  assert.equal(m.slides[1].hidden, false);
}

/* ── Slide numbers are 1-based and ordered ───────────────────── */
{
  const m = meta([{}, {}, {}]);
  assert.deepEqual(
    m.slides.map((slide) => slide.slide),
    [1, 2, 3],
  );
}

/* ── Empty deck: no slides is not an error ───────────────────── */
{
  const empty = meta([], { slideCount: 0 });
  assert.equal(empty.slideCount, 0);
  assert.deepEqual(empty.slides, []);
  assert.deepEqual(empty.slideWidth, { emu: W, pt: 960, inch: 13.333, cm: 33.867, px: 1280 });
  assert.equal(empty.aspectRatio, 1.7778);

  // An empty deck that also reports no slide size reports zeros instead of throwing.
  const sizeless = meta([], { slideCount: 0, slideWidthEmu: 0, slideHeightEmu: 0 });
  assert.equal(sizeless.slideCount, 0);
  assert.deepEqual(sizeless.slides, []);
  assert.deepEqual(sizeless.slideWidth, { emu: 0, pt: 0, inch: 0, cm: 0, px: 0 });
  assert.equal(sizeless.aspectRatio, 0);
}

/* ── Validation ──────────────────────────────────────────────── */
assert.throws(() => meta([{}], { slideWidthEmu: 0 }), /no usable slide size/);
assert.throws(() => meta([{}], { slideHeightEmu: 0 }), /no usable slide size/);
assert.throws(() => meta([{}], { slideCount: 3 }), /Only 1 of 3 slides/);
assert.doesNotThrow(() => meta([{}, {}], { slideCount: 2 }));

/* ── pickTitleText ───────────────────────────────────────────── */
assert.equal(pickTitleText([]), null);
assert.equal(pickTitleText([{ text: "   ", fontSize: 99 }]), null);
assert.equal(pickTitleText([{ text: "  A  ", fontSize: 10 }]), "A");
assert.equal(
  pickTitleText([
    { text: "First", fontSize: 20 },
    { text: "Second", fontSize: 20 },
    { text: "Third", fontSize: 30 },
  ]),
  "Third",
);

console.log("✔ metadata unit tests passed");

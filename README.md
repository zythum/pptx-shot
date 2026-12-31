# pptx-shot

[![npm version](https://img.shields.io/npm/v/pptx-shot.svg)](https://www.npmjs.com/package/pptx-shot)
[![npm downloads](https://img.shields.io/npm/dm/pptx-shot.svg)](https://www.npmjs.com/package/pptx-shot)
[![license](https://img.shields.io/npm/l/pptx-shot.svg)](./LICENSE)

English | [中文](./README_CN.md)

Render PowerPoint (`.pptx`) slides to images — **Node, browser, CLI and MCP**, in one package.

No LibreOffice, no headless browser, no Docker: it runs in-process.

- **Node** — `@silurus/ooxml/node` + `@napi-rs/canvas` (Skia)
- **Browser** — `@silurus/ooxml/pptx` + `OffscreenCanvas` / DOM `<canvas>`
- **CLI** — `npx pptx-shot deck.pptx`
- **MCP** — `npx pptx-shot mcp`, so a multimodal agent can look at the deck it generated

## Install

```bash
npm install pptx-shot
```

## Node

```ts
import { readFile, writeFile } from "node:fs/promises";
import { renderPptx } from "pptx-shot";

const bytes = new Uint8Array(await readFile("deck.pptx"));

const images = await renderPptx(bytes, {
  width: 1280,
  dpr: 2, // → 2560px wide slides
  format: "jpeg",
  quality: 90,
  slide: "1-4", // "3" | "1-4" | "1,3,5" | [1, 3] | 3 — default: all slides
  fonts: ["fonts/Inter.ttf"], // register the deck's fonts or metrics drift
});

await writeFile("slide-1.jpg", images[0].data);
console.log(images[0].width, images[0].height, images[0].slides); // 2560 1440 [1]
```

`renderPptxFile("deck.pptx", options)` is a convenience for the read-file step.

### Metadata

```ts
import { readFile } from "node:fs/promises";
import { getPptxMetadata } from "pptx-shot";

const meta = await getPptxMetadata(new Uint8Array(await readFile("deck.pptx")));

meta.slideCount; // 8
meta.slideWidth.inch; // 13.333   (also: .emu / .pt / .cm / .px)
meta.slideHeight.inch; // 7.5
meta.aspectRatio; // 1.7778
meta.slides[0]; // { slide: 1, title: "...", notes: "...", hidden: false, commentCount: 0 }
```

`getPptxMetadataFile("deck.pptx")` is the read-the-file convenience. `title` is the
title-placeholder text when the slide has one, else the largest-font text block;
`notes` is the speaker notes verbatim (`null` when the slide has none);
`commentCount` is the number of review comments anchored to the slide.
A deck with no slides is not an error: `slideCount` is `0` and `slides` is `[]`.

## Browser

```ts
import { renderPptx } from "pptx-shot/browser";

const images = await renderPptx(new Uint8Array(await file.arrayBuffer()), {
  width: 1280,
  dpr: 2,
  format: "jpeg",
});

const url = URL.createObjectURL(new Blob([images[0].data], { type: "image/jpeg" }));
```

This entry imports no Node built-ins. Fonts are passed through to `@silurus/ooxml`
via the `fonts` option (`googleFonts()`, `fontFiles()`, ...).

Metadata works the same way: `await getPptxMetadata(bytes)` returns a `PptxMetadata`
object (it lays each slide out once to collect its text). One difference: the
browser picks `title` by font size only — `@silurus/ooxml/pptx` does not expose
placeholder kinds — so a deck whose title placeholder is smaller than another text
block can get a different `title` here than in Node.

Under the hood it uses `@silurus/ooxml/pptx`'s browser build: the parser ships as
`.wasm` assets resolved through `new URL(..., import.meta.url)` and parsing runs in
a Worker. The bundler notes in the `@silurus/ooxml` README apply (webpack 5 /
Next.js / Vite 8 work with zero config; Vite 7 dev and esbuild/Angular CLI need
their documented workaround).

## CLI

```bash
npx pptx-shot deck.pptx                        # all slides → pptx-shot-out/slide-XX.jpg
npx pptx-shot deck.pptx --long                 # one tall image
npx pptx-shot deck.pptx -s 3 -o out/s3.png     # one slide as PNG
npx pptx-shot deck.pptx -s 1-4 --long -o out.jpg
npx pptx-shot deck.pptx --json                  # machine-readable output
```

| Option | Description |
|---|---|
| `-i, --input <file>` | `.pptx` to render (same as the positional argument) |
| `-o, --out <path>` | Output file (single image) or directory (multiple slides). Default `pptx-shot-out/` |
| `-s, --slide <spec>` | 1-based selector: `"3"` \| `"1-4"` \| `"1,3,5"`. Default: all slides |
| `-w, --width <px>` | CSS width of one slide. Default `1280` |
| `--dpr <n>` | Device pixel ratio / scale. Default `2` |
| `--format <fmt>` | `jpeg` \| `png` \| `webp`. Default `jpeg`, or the `--out` file extension |
| `--quality <n>` | JPEG / WebP quality 1-100. Default `90` |
| `--long` | Stitch the selected slides into one image |
| `--columns <n>` | Columns in the long image. Default `1` |
| `--gap <px>` | Gap between slides in the long image, CSS px. Default `24` |
| `--bg <hex>` | Long-image background, hex without `#`. Default `FFFFFF`; `none` = transparent |
| `--font <file>` | Extra font file (`.ttf` / `.otf` / `.woff`) to register (repeatable) |
| `--cjk <lang>` | CJK fallback: `auto` \| `sc` \| `tc` \| `hk` \| `jp` \| `kr` |
| `--json` | Print machine-readable output |

### Metadata (`pptx-shot meta`)

No rendering — reads the deck's size, slide count, titles, notes and flags:

```bash
npx pptx-shot meta deck.pptx          # human-readable summary
npx pptx-shot meta deck.pptx --json   # everything, including full notes text
```

```
deck.pptx
  8 slides · 13.333 × 7.5 in · 16:9
  1280 × 720 px · 960 × 540 pt · 33.867 × 19.05 cm

   1  Getting Started with pptxgen-ts-starter
      notes: [Hook] Welcome—this entire presentation is generated from JSX and TypeS…  (9 lines)
   2  Agenda
      notes: [Hook] The starter becomes simple when you see three primitives and one…  (9 lines)
```

`--json` prints `{ file, slideCount, slideWidth, slideHeight, aspectRatio, slides }`,
where each slide is `{ slide, title, notes, hidden, commentCount }` and every length
carries `emu / pt / inch / cm / px`.

## MCP

```json
{
  "mcpServers": {
    "pptx-shot": {
      "command": "npx",
      "args": ["-y", "pptx-shot", "mcp"]
    }
  }
}
```

Two tools:

- `render_pptx`: pass a `.pptx` path, get the slides back as MCP image content
  (plus a JSON summary). Supports `slide`, `width`, `dpr`, `format`, `quality`,
  `long`, `columns`, `gap`, `bg`, `fonts`, `cjkFallback`.
- `get_pptx_metadata`: pass a `.pptx` path, get back the `PptxMetadata` JSON —
  slide size, aspect ratio, slide count, and per-slide title, speaker notes,
  hidden flag and comment count. Nothing is rendered, so it is cheap to call first.

## Options (`RenderOptions`)

| Option | Default | Description |
|---|---|---|
| `width` | `1280` | CSS width of one slide in px |
| `dpr` | `2` | Device pixel ratio / scale |
| `format` | `"jpeg"` | `"png"` \| `"jpeg"` \| `"webp"` |
| `quality` | `90` | JPEG / WebP quality 1-100 |
| `slide` | all | 1-based selector: string, number, or number[] |
| `long` | `false` | Stitch the selected slides into one image |
| `columns` | `1` | Columns in the long image |
| `gap` | `24` | Gap between slides in the long image, CSS px |
| `bg` | `"FFFFFF"` | Long-image background hex, or `"none"` |
| `cjkFallback` | `"auto"` | `auto` \| `sc` \| `tc` \| `hk` \| `jp` \| `kr` |
| `fonts` | — | Node: file paths. Browser: `@silurus/ooxml` font sources |
| `onWarning` | `console.warn` | Called with non-fatal warnings |

`renderPptx` resolves to `RenderedImage[]`: `{ data: Uint8Array, format, width, height, slides }`.

## Edge cases

An empty deck (a valid `.pptx` whose `<p:sldIdLst/>` is empty) is **not** an error:

| Situation | Behaviour |
|---|---|
| Empty deck → `getPptxMetadata` / `pptx-shot meta` | `slideCount: 0`, `slides: []`; the reported slide size is kept. A deck that also has no `<p:sldSz>` reports sizes of `0` and `aspectRatio: 0` |
| Empty deck → `renderPptx` / `pptx-shot deck.pptx` | `[]`; `--json` prints `{"images": []}`, text output prints `(no slides)`, exit code `0` |
| Empty deck → `long` | one blank image at slide size (just the `bg` fill, `slides: []`); CLI prints `(blank page)` |
| Empty deck + explicit `slide` selector | `Slide 1 is out of range — the deck has 0 slides` |
| Slide with no text / notes | `title: null`, `notes: null`, `commentCount: 0`, `hidden: false` |
| Whitespace-only notes | `notes: null`; non-blank notes are kept verbatim |
| Hidden slide | still rendered by `renderPptx`; `hidden: true` in the metadata |
| Only N of M slides could be read | metadata throws `Only N of M slides could be read` instead of under-reporting |
| Slides exist but no usable slide size | metadata throws `The presentation has no usable slide size` |
| Title: Node / CLI / MCP vs browser | Node/CLI/MCP prefer the `title`/`ctrTitle` placeholder, else the largest-font text block; the browser entry only has font sizes, so the two can differ (see [Browser](#browser)) |
| `long` image bounds | above 32767px per side throws (Skia surface limit); above 16384px a warning is emitted |

## Notes

- **Fonts matter.** Register the fonts the deck uses (Node: `.ttf`/`.otf`/`.woff` paths;
  browser: `@silurus/ooxml` font sources) or text falls back to a system font and
  line breaks / overflow no longer match the design. `.woff2` is not supported.
- Rendering fidelity comes from [`@silurus/ooxml`](https://github.com/yukiyokotani/office-open-xml-viewer)
  (MIT) — the same engine as its browser viewer.

## Development

```bash
npm run build        # tsc → dist/
npm run test         # node smoke + browser smoke (system Chrome via playwright-core + Vite)
npm run test:node
npm run test:browser
```

## License

MIT

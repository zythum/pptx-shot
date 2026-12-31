# pptx-shot

[![npm version](https://img.shields.io/npm/v/pptx-shot.svg)](https://www.npmjs.com/package/pptx-shot)
[![npm downloads](https://img.shields.io/npm/dm/pptx-shot.svg)](https://www.npmjs.com/package/pptx-shot)
[![license](https://img.shields.io/npm/l/pptx-shot.svg)](./LICENSE)

[English](./README.md) | 中文

把一个 PowerPoint（`.pptx`）渲染成图片 —— **Node、浏览器、CLI、MCP** 四种用法，一个包搞定。

不需要 LibreOffice，不需要 headless 浏览器，不需要 Docker —— 全部在进程内完成。

- **Node** —— `@silurus/ooxml/node` + `@napi-rs/canvas`（Skia）
- **浏览器** —— `@silurus/ooxml/pptx` + `OffscreenCanvas` / DOM `<canvas>`
- **CLI** —— `npx pptx-shot deck.pptx`
- **MCP** —— `npx pptx-shot mcp`，让多模态 agent 能"看一眼"自己生成的 deck

## 安装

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
  dpr: 2, // → 2560px 宽的幻灯片
  format: "jpeg",
  quality: 90,
  slide: "1-4", // "3" | "1-4" | "1,3,5" | [1, 3] | 3 —— 默认：全部
  fonts: ["fonts/Inter.ttf"], // 注册 deck 用的字体，否则字宽会偏
});

await writeFile("slide-1.jpg", images[0].data);
console.log(images[0].width, images[0].height, images[0].slides); // 2560 1440 [1]
```

`renderPptxFile("deck.pptx", options)` 是省掉"读文件"这一步的便捷写法。

### Metadata

```ts
import { readFile } from "node:fs/promises";
import { getPptxMetadata } from "pptx-shot";

const meta = await getPptxMetadata(new Uint8Array(await readFile("deck.pptx")));

meta.slideCount; // 8
meta.slideWidth.inch; // 13.333   （还有 .emu / .pt / .cm / .px）
meta.slideHeight.inch; // 7.5
meta.aspectRatio; // 1.7778
meta.slides[0]; // { slide: 1, title: "...", notes: "...", hidden: false, commentCount: 0 }
```

`getPptxMetadataFile("deck.pptx")` 是省掉"读文件"这一步的便捷写法。`title` 取标题占位符的
文本，没有占位符时取该页字号最大的文本块；`notes` 是演讲者备注原文（没有备注时为 `null`）；
`commentCount` 是该页挂的批注条数。没有内容的 deck 不算错误：`slideCount` 为 `0`，
`slides` 为空数组。

## 浏览器

```ts
import { renderPptx } from "pptx-shot/browser";

const images = await renderPptx(new Uint8Array(await file.arrayBuffer()), {
  width: 1280,
  dpr: 2,
  format: "jpeg",
});

const url = URL.createObjectURL(new Blob([images[0].data], { type: "image/jpeg" }));
```

这个入口不引用任何 Node 内置模块。字体通过 `fonts` 选项原样传给 `@silurus/ooxml`
（`googleFonts()`、`fontFiles()` 等）。

浏览器里同样可以读 metadata：`await getPptxMetadata(bytes)` 返回 `PptxMetadata`
对象（为了拿到文本，它会把每页排版一遍）。有一处差异：浏览器端 `title` 只按字号选 ——
`@silurus/ooxml/pptx` 不暴露占位符类型 —— 所以当某页的标题占位符字号不是最大时，
浏览器给出的 `title` 可能和 Node 端不同。

底层用的是 `@silurus/ooxml/pptx` 的浏览器构建：解析器以 `.wasm` 资源形式提供，
通过 `new URL(..., import.meta.url)` 解析，并在 Worker 中运行。打包器的注意事项
与 `@silurus/ooxml` 的 README 一致（webpack 5 / Next.js / Vite 8 零配置即可；Vite 7
dev 与 esbuild/Angular CLI 需要按其文档做配置）。

## CLI

```bash
npx pptx-shot deck.pptx                        # 全部页面 → pptx-shot-out/slide-XX.jpg
npx pptx-shot deck.pptx --long                 # 一张长图
npx pptx-shot deck.pptx -s 3 -o out/s3.png     # 单页，输出 PNG
npx pptx-shot deck.pptx -s 1-4 --long -o out.jpg
npx pptx-shot deck.pptx --json                  # 机器可读输出
```

| 选项 | 说明 |
|---|---|
| `-i, --input <file>` | 要渲染的 `.pptx`（与位置参数等价） |
| `-o, --out <path>` | 输出文件（单图）或目录（多页）。默认 `pptx-shot-out/` |
| `-s, --slide <spec>` | 1-based 选页：`"3"` \| `"1-4"` \| `"1,3,5"`。默认：全部 |
| `-w, --width <px>` | 单页 CSS 宽度。默认 `1280` |
| `--dpr <n>` | 设备像素比 / 缩放。默认 `2` |
| `--format <fmt>` | `jpeg` \| `png` \| `webp`。默认 `jpeg`，或跟随 `--out` 扩展名 |
| `--quality <n>` | JPEG / WebP 质量 1-100。默认 `90` |
| `--long` | 把选中的页面拼成一张图 |
| `--columns <n>` | 长图的列数。默认 `1` |
| `--gap <px>` | 长图页间距，CSS px。默认 `24` |
| `--bg <hex>` | 长图背景色，不带 `#` 的十六进制。默认 `FFFFFF`；`none` = 透明 |
| `--font <file>` | 额外注册的字体文件（`.ttf` / `.otf` / `.woff`），可重复 |
| `--cjk <lang>` | 中日韩回退：`auto` \| `sc` \| `tc` \| `hk` \| `jp` \| `kr` |
| `--json` | 输出机器可读结果 |

### Metadata（`pptx-shot meta`）

不做渲染，只读尺寸、页数、标题、备注和标记：

```bash
npx pptx-shot meta deck.pptx          # 人读摘要
npx pptx-shot meta deck.pptx --json   # 全部字段，含完整备注文本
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

`--json` 输出 `{ file, slideCount, slideWidth, slideHeight, aspectRatio, slides }`，
每页是 `{ slide, title, notes, hidden, commentCount }`，每种长度都带 `emu / pt / inch / cm / px`。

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

两个工具：

- `render_pptx`：传入 `.pptx` 路径，拿回 MCP 图片内容（外加一段 JSON 摘要）。支持
  `slide`、`width`、`dpr`、`format`、`quality`、`long`、`columns`、`gap`、`bg`、
  `fonts`、`cjkFallback`。
- `get_pptx_metadata`：传入 `.pptx` 路径，拿回 `PptxMetadata` JSON —— 尺寸、宽高比、
  页数，以及每页的标题、演讲者备注、hidden 标记和评论数。不渲染，所以适合先调一次摸底。

## 选项（`RenderOptions`）

| 选项 | 默认值 | 说明 |
|---|---|---|
| `width` | `1280` | 单页 CSS 宽度（px） |
| `dpr` | `2` | 设备像素比 / 缩放 |
| `format` | `"jpeg"` | `"png"` \| `"jpeg"` \| `"webp"` |
| `quality` | `90` | JPEG / WebP 质量 1-100 |
| `slide` | 全部 | 1-based 选页：字符串、数字或数字数组 |
| `long` | `false` | 把选中的页面拼成一张图 |
| `columns` | `1` | 长图的列数 |
| `gap` | `24` | 长图页间距，CSS px |
| `bg` | `"FFFFFF"` | 长图背景色十六进制，或 `"none"` |
| `cjkFallback` | `"auto"` | `auto` \| `sc` \| `tc` \| `hk` \| `jp` \| `kr` |
| `fonts` | — | Node：文件路径。浏览器：`@silurus/ooxml` 字体源 |
| `onWarning` | `console.warn` | 收到非致命警告时回调 |

`renderPptx` 返回 `RenderedImage[]`：`{ data: Uint8Array, format, width, height, slides }`。

## 边界情况

空 deck（合法 `.pptx`，但 `<p:sldIdLst/>` 是空的）**不算报错**：

| 情况 | 行为 |
|---|---|
| 空 deck → `getPptxMetadata` / `pptx-shot meta` | `slideCount: 0`、`slides: []`；照常报尺寸。连 `<p:sldSz>` 都没有时尺寸为 `0`、`aspectRatio: 0` |
| 空 deck → `renderPptx` / `pptx-shot deck.pptx` | `[]`；`--json` 输出 `{"images": []}`，文本输出 `(no slides)`，退出码 `0` |
| 空 deck → `long` | 一张同尺寸的空白图（只铺 `bg` 底色，`slides: []`）；CLI 显示 `(blank page)` |
| 空 deck + 显式 `slide` 选择器 | `Slide 1 is out of range — the deck has 0 slides` |
| 页里没有文字 / 没有备注 | `title: null`、`notes: null`、`commentCount: 0`、`hidden: false` |
| 备注只有空白字符 | `notes: null`；非空备注原样保留 |
| 隐藏页 | `renderPptx` 照样渲染；metadata 里 `hidden: true` |
| 只解析出 M 页里的 N 页 | metadata 抛 `Only N of M slides could be read`，不静默少报 |
| 有页但没有可用尺寸 | metadata 抛 `The presentation has no usable slide size` |
| title：Node / CLI / MCP 与浏览器 | Node/CLI/MCP 优先 `title`/`ctrTitle` 占位符，否则取字号最大的文本块；浏览器只有字号信息，两边可能不同（见[浏览器](#浏览器)） |
| `long` 尺寸上限 | 单边超过 32767px 直接抛错（Skia 表面限制）；超过 16384px 给出警告 |

## 注意

- **字体很关键。** 注册 deck 用到的字体（Node：`.ttf`/`.otf`/`.woff` 路径；浏览器：
  `@silurus/ooxml` 字体源），否则文字会回退到系统字体，换行 / 溢出就不再和设计一致。
  不支持 `.woff2`。
- 渲染保真度来自 [`@silurus/ooxml`](https://github.com/yukiyokotani/office-open-xml-viewer)（MIT）——
  和它的浏览器查看器是同一套引擎。

## 开发

```bash
npm run build        # tsc → dist/
npm run test         # node smoke + 浏览器 smoke（Vite + playwright-core 调系统 Chrome）
npm run test:node
npm run test:browser
```

## 许可

MIT

/**
 * pptx-shot — Node entry.
 *
 * Canvas 2D backend: @napi-rs/canvas (Skia, prebuilt binaries).
 * Rendering: @silurus/ooxml/node (the same OOXML engine as the browser viewer).
 */

import fs from "node:fs";
import path from "node:path";
import { readFile } from "node:fs/promises";
import { createCanvas, GlobalFonts, loadImage, type Canvas } from "@napi-rs/canvas";
import {
  openPptxPresentation,
  type NodeCanvasFactory,
  type NodeCanvasLike,
  type PptxPresentationSession,
} from "@silurus/ooxml/node";
import {
  buildMetadata,
  renderWithBackend,
  type Backend,
  type BackendSession,
  type MetadataSlideInput,
  type PptxMetadata,
  type RenderOptions,
  type RenderedImage,
  type ShotCanvas,
} from "./core.js";

export {
  DEFAULT_BG,
  DEFAULT_DPR,
  DEFAULT_FORMAT,
  DEFAULT_GAP,
  DEFAULT_QUALITY,
  DEFAULT_WIDTH,
  extensionFor,
  mimeTypeFor,
  normalizeBackground,
  normalizeFormat,
  resolveSlides,
  type ImageFormat,
  type PptxMetadata,
  type RenderOptions,
  type RenderedImage,
  type SlideMetadata,
  type SlideSelector,
  type SlideSize,
} from "./core.js";

type PptxSlide = Parameters<PptxPresentationSession["renderSlide"]>[1];

const factory: NodeCanvasFactory = {
  createCanvas: (width, height) => createCanvas(width, height),
  loadImage: (buffer) =>
    loadImage(
      buffer instanceof Uint8Array
        ? Buffer.from(buffer.buffer, buffer.byteOffset, buffer.byteLength)
        : Buffer.from(new Uint8Array(buffer)),
    ),
};

const FONT_EXTENSIONS = new Set([".ttf", ".otf", ".woff"]);

/**
 * Register font files so text metrics match the deck's design.
 * Register the fonts your deck uses, or text falls back to a system font.
 */
export function registerFonts(fonts: readonly string[]): void {
  for (const file of fonts) {
    const abs = path.resolve(file);
    if (!fs.existsSync(abs)) {
      throw new Error(`Font file not found: ${file}`);
    }
    const ext = path.extname(abs).toLowerCase();
    if (!FONT_EXTENSIONS.has(ext)) {
      throw new Error(
        `Unsupported font file: ${file} — must be .ttf/.otf/.woff (.woff2 is not supported)`,
      );
    }
    if (!GlobalFonts.registerFromPath(abs)) {
      console.error(`⚠ Could not register font: ${abs}`);
    }
  }
}

function toBytes(buffer: Buffer | Uint8Array): Uint8Array {
  return new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
}

const nodeBackend: Backend = {
  createCanvas(width, height) {
    return createCanvas(width, height) as unknown as ShotCanvas;
  },

  async encode(canvas, format, quality) {
    const c = canvas as unknown as Canvas;
    if (format === "png") return toBytes(c.toBuffer("image/png"));
    if (format === "jpeg") return toBytes(c.toBuffer("image/jpeg", quality));
    return toBytes(c.toBuffer("image/webp", quality));
  },

  async open(bytes, { cjkFallback }) {
    const session = await openPptxPresentation(
      bytes,
      cjkFallback ? { cjkFallback } : undefined,
    );

    // session.slides() is one-pass and closes the session when it finishes, so
    // pull slides lazily and render while the generator is still alive.
    const iterator = session.slides()[Symbol.asyncIterator]();
    const slides: PptxSlide[] = [];

    const slideAt = async (index: number): Promise<PptxSlide> => {
      while (slides.length <= index) {
        const next = await iterator.next();
        if (next.done) {
          throw new Error(
            `Slide ${index + 1} is out of range — the deck has ${session.slideCount} slide${session.slideCount === 1 ? "" : "s"}`,
          );
        }
        slides.push(next.value);
      }
      return slides[index]!;
    };

    const backendSession: BackendSession = {
      slideCount: session.slideCount,
      slideWidth: session.slideWidth,
      slideHeight: session.slideHeight,

      async renderSlide(index, canvas, options) {
        await session.renderSlide(canvas as unknown as NodeCanvasLike, await slideAt(index), {
          width: options.width,
          dpr: options.dpr,
          factory,
        });
      },

      close: () => session.close(),
    };
    return backendSession;
  },
};

export interface NodeRenderOptions extends RenderOptions {
  /** Extra font files (.ttf/.otf/.woff) to register before rendering. */
  fonts?: readonly string[];
}

/**
 * Rasterize .pptx bytes into slide images.
 *
 * @example
 * import { readFile } from "node:fs/promises";
 * import { renderPptx } from "pptx-shot";
 *
 * const images = await renderPptx(new Uint8Array(await readFile("deck.pptx")));
 * await writeFile("slide-1.jpg", images[0].data);
 */
export async function renderPptx(
  bytes: Uint8Array,
  options: NodeRenderOptions = {},
): Promise<RenderedImage[]> {
  if (options.fonts?.length) registerFonts(options.fonts);
  return renderWithBackend(nodeBackend, bytes, options);
}

/** Read a .pptx from disk and rasterize it into slide images. */
export async function renderPptxFile(
  input: string,
  options: NodeRenderOptions = {},
): Promise<RenderedImage[]> {
  const bytes = new Uint8Array(await readFile(input));
  return renderPptx(bytes, options);
}

/**
 * Read a .pptx's metadata — slide size, slide count, and per-slide title /
 * speaker notes / hidden flag / comment count — without rendering anything.
 *
 * @example
 * import { getPptxMetadataFile } from "pptx-shot";
 *
 * const meta = await getPptxMetadataFile("deck.pptx");
 * console.log(meta.slideCount, meta.slideWidth.inch, meta.aspectRatio);
 * console.log(meta.slides[0].title, meta.slides[0].notes);
 */
export async function getPptxMetadata(bytes: Uint8Array): Promise<PptxMetadata> {
  const session = await openPptxPresentation(bytes);
  try {
    const slides: MetadataSlideInput[] = [];
    for await (const slide of session.slides()) slides.push(slide);
    return buildMetadata({
      slideWidthEmu: session.slideWidth,
      slideHeightEmu: session.slideHeight,
      slideCount: session.slideCount,
      slides,
    });
  } finally {
    await session.close();
  }
}

/** Read a .pptx from disk and return its metadata. */
export async function getPptxMetadataFile(input: string): Promise<PptxMetadata> {
  const bytes = new Uint8Array(await readFile(input));
  return getPptxMetadata(bytes);
}

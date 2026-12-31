/**
 * pptx-shot — browser entry.
 *
 * Canvas 2D backend: OffscreenCanvas (or a DOM <canvas> when OffscreenCanvas
 * is unavailable). Rendering: @silurus/ooxml/pptx.
 *
 * No Node built-ins are imported here, so bundlers can ship this entry to the
 * browser without polyfills.
 */

import { PptxPresentation, type FontSource, type PptxTextRunInfo } from "@silurus/ooxml/pptx";
import {
  buildMetadata,
  mimeTypeFor,
  pickTitleText,
  renderWithBackend,
  type Backend,
  type BackendSession,
  type ImageFormat,
  type MetadataSlideInput,
  type PptxMetadata,
  type RenderOptions,
  type RenderedImage,
  type ShotCanvas,
  type SlideSelector,
  type TitleCandidate,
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

type BrowserCanvas = HTMLCanvasElement | OffscreenCanvas;

function makeCanvas(width: number, height: number): BrowserCanvas {
  if (typeof OffscreenCanvas !== "undefined") return new OffscreenCanvas(width, height);
  if (typeof document !== "undefined") {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    return canvas;
  }
  throw new Error(
    "pptx-shot/browser needs OffscreenCanvas or a DOM canvas (neither is available in this runtime)",
  );
}

async function encodeCanvas(
  canvas: BrowserCanvas,
  format: ImageFormat,
  quality: number,
): Promise<Uint8Array> {
  const type = mimeTypeFor(format);
  const q = format === "png" ? undefined : Math.min(1, Math.max(0.01, quality / 100));

  if (typeof OffscreenCanvas !== "undefined" && canvas instanceof OffscreenCanvas) {
    const blob = await canvas.convertToBlob({ type, quality: q });
    return new Uint8Array(await blob.arrayBuffer());
  }

  const element = canvas as HTMLCanvasElement;
  const blob = await new Promise<Blob>((resolve, reject) => {
    element.toBlob(
      (result) => (result ? resolve(result) : reject(new Error("canvas.toBlob returned null"))),
      type,
      q,
    );
  });
  return new Uint8Array(await blob.arrayBuffer());
}

function createBrowserBackend(fonts?: readonly FontSource[]): Backend {
  return {
    createCanvas(width, height) {
      return makeCanvas(width, height) as unknown as ShotCanvas;
    },

    encode: (canvas, format, quality) =>
      encodeCanvas(canvas as unknown as BrowserCanvas, format, quality),

    async open(bytes, { cjkFallback }) {
      const buffer = bytes.buffer.slice(
        bytes.byteOffset,
        bytes.byteOffset + bytes.byteLength,
      ) as ArrayBuffer;

      const presentation = await PptxPresentation.load(buffer, {
        ...(cjkFallback ? { cjkFallback } : {}),
        ...(fonts ? { fonts } : {}),
      });
      await presentation.waitUntilLayoutComplete();

      const session: BackendSession = {
        slideCount: presentation.slideCount,
        slideWidth: presentation.slideWidth,
        slideHeight: presentation.slideHeight,

        async renderSlide(index, canvas, options) {
          await presentation.renderSlide(canvas as unknown as BrowserCanvas, index, {
            width: options.width,
            dpr: options.dpr,
          });
        },

        close: async () => {
          presentation.destroy();
        },
      };
      return session;
    },
  };
}

export interface BrowserRenderOptions extends RenderOptions {
  /** Font sources handed to @silurus/ooxml (e.g. googleFonts(), fontFiles(), ...). */
  fonts?: readonly FontSource[];
}

/**
 * Rasterize .pptx bytes into slide images in the browser (or a worker).
 *
 * @example
 * import { renderPptx } from "pptx-shot/browser";
 *
 * const images = await renderPptx(new Uint8Array(await file.arrayBuffer()));
 * const url = URL.createObjectURL(new Blob([images[0].data], { type: "image/jpeg" }));
 */
export async function renderPptx(
  bytes: Uint8Array,
  options: BrowserRenderOptions = {},
): Promise<RenderedImage[]> {
  return renderWithBackend(createBrowserBackend(options.fonts), bytes, options);
}

/* ------------------------------------------------------------------ */
/*  Metadata                                                           */
/* ------------------------------------------------------------------ */

/** Browser layout reports text as flat runs — group them per element so the
 *  title heuristic ("biggest font wins") matches the Node entry's font-size
 *  rule. OOXML runs concatenate without separators, so join with "". */
function titleCandidatesFromRuns(runs: readonly PptxTextRunInfo[]): TitleCandidate[] {
  const groups = new Map<string, PptxTextRunInfo[]>();
  runs.forEach((run, index) => {
    const key = `${run.elementIndex ?? run.shapeId ?? index}`;
    const group = groups.get(key);
    if (group) group.push(run);
    else groups.set(key, [run]);
  });

  const candidates: TitleCandidate[] = [];
  for (const group of groups.values()) {
    let fontSize = 0;
    for (const run of group) fontSize = Math.max(fontSize, run.fontSize);
    let text = "";
    for (const run of group) {
      if (run.fontSize === fontSize) text += run.text;
    }
    candidates.push({ text, fontSize });
  }
  return candidates;
}

/**
 * Read a .pptx's metadata in the browser — slide size, slide count, and
 * per-slide title / speaker notes / hidden flag / comment count.
 *
 * Note: the title is picked by font size only. `@silurus/ooxml/pptx` does not
 * expose placeholder kinds, so a deck whose title placeholder is smaller than
 * another text block can get a different `title` here than in the Node entry.
 * Each slide is laid out once to collect its text runs.
 */
export async function getPptxMetadata(bytes: Uint8Array): Promise<PptxMetadata> {
  const buffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  ) as ArrayBuffer;

  const presentation = await PptxPresentation.load(buffer);
  try {
    const slides: MetadataSlideInput[] = [];
    for (let index = 0; index < presentation.slideCount; index++) {
      const runs = await presentation.collectSlideRuns(index);
      slides.push({
        title: pickTitleText(titleCandidatesFromRuns(runs)),
        notes: presentation.getNotes(index),
        hidden: presentation.isHidden(index),
        comments: presentation.getComments(index),
      });
    }
    return buildMetadata({
      slideWidthEmu: presentation.slideWidth,
      slideHeightEmu: presentation.slideHeight,
      slideCount: presentation.slideCount,
      slides,
    });
  } finally {
    presentation.destroy();
  }
}

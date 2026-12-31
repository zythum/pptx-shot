/**
 * pptx-shot — isomorphic core.
 *
 * Everything in this module must stay free of Node built-ins and DOM globals so
 * both the Node and the browser entry can import it.
 */

import type { CjkFallback } from "@silurus/ooxml/pptx";

export type ImageFormat = "png" | "jpeg" | "webp";

/** 1-based slide selector: "3", "1-4", "1,3,5", 3, or [1, 3]. Default: all slides. */
export type SlideSelector = string | number | readonly number[];

export interface RenderOptions {
  /** CSS width of one slide in px. Default: 1280 */
  width?: number;
  /** Device pixel ratio / scale factor. Default: 2 */
  dpr?: number;
  /** Output format. Default: jpeg */
  format?: ImageFormat;
  /** JPEG / WebP quality 1-100. Default: 90 */
  quality?: number;
  /** 1-based slide selector. Default: all slides. */
  slide?: SlideSelector;
  /** Stitch the selected slides into one image. */
  long?: boolean;
  /** Columns in the long image. Default: 1 (vertical stack) */
  columns?: number;
  /** Gap between slides in the long image, CSS px. Default: 24 */
  gap?: number;
  /** Long-image background: hex without "#", "#rrggbb", or "none". Default: FFFFFF */
  bg?: string;
  /** CJK fallback: auto | sc | tc | hk | jp | kr. Default: auto */
  cjkFallback?: CjkFallback;
  /** Called with non-fatal warnings. Default: console.warn */
  onWarning?: (message: string) => void;
}

export interface RenderedImage {
  /** Encoded image bytes (PNG / JPEG / WebP). */
  data: Uint8Array;
  format: ImageFormat;
  width: number;
  height: number;
  /** 1-based slide numbers contained in this image. */
  slides: number[];
}

export const DEFAULT_WIDTH = 1280;
export const DEFAULT_DPR = 2;
export const DEFAULT_QUALITY = 90;
export const DEFAULT_GAP = 24;
export const DEFAULT_BG = "FFFFFF";
export const DEFAULT_FORMAT: ImageFormat = "jpeg";

/** Skia raster surfaces cap out at 32767px per side; PNG viewers choke far earlier. */
export const MAX_IMAGE_SIDE = 32767;
export const WARN_IMAGE_SIDE = 16384;

/* ------------------------------------------------------------------ */
/*  Canvas / backend contract                                          */
/* ------------------------------------------------------------------ */

/** Minimal structural canvas contract shared by @napi-rs/canvas and the DOM. */
export interface ShotContext2D {
  fillStyle: string;
  fillRect(x: number, y: number, w: number, h: number): void;
  drawImage(image: ShotCanvas, dx: number, dy: number): void;
}

export interface ShotCanvas {
  width: number;
  height: number;
  getContext(kind: "2d"): ShotContext2D;
}

export interface BackendSession {
  readonly slideCount: number;
  readonly slideWidth: number;
  readonly slideHeight: number;
  renderSlide(
    index: number,
    canvas: ShotCanvas,
    options: { width: number; dpr: number },
  ): Promise<void>;
  close(): Promise<void>;
}

export interface Backend {
  createCanvas(width: number, height: number): ShotCanvas;
  encode(canvas: ShotCanvas, format: ImageFormat, quality: number): Promise<Uint8Array>;
  open(bytes: Uint8Array, options: { cjkFallback?: CjkFallback }): Promise<BackendSession>;
}

/* ------------------------------------------------------------------ */
/*  Helpers                                                            */
/* ------------------------------------------------------------------ */

export function mimeTypeFor(format: ImageFormat): string {
  return format === "png" ? "image/png" : format === "jpeg" ? "image/jpeg" : "image/webp";
}

export function extensionFor(format: ImageFormat): string {
  return format === "jpeg" ? "jpg" : format;
}

export function normalizeFormat(value: string | undefined): ImageFormat {
  const raw = (value ?? DEFAULT_FORMAT).toLowerCase();
  const normalized = raw === "jpg" ? "jpeg" : raw;
  if (normalized !== "png" && normalized !== "jpeg" && normalized !== "webp") {
    throw new Error(`Unsupported format "${value}" (expected png, jpeg or webp)`);
  }
  return normalized;
}

/** Accept "FFFFFF", "#FFFFFF"; "none" / "transparent" → null (no fill). */
export function normalizeBackground(value: string): string | null {
  const raw = value.trim();
  if (raw === "none" || raw === "transparent") return null;
  const hex = raw.replace(/^#/, "");
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) {
    throw new Error(`Invalid bg "${value}" (expected a 6-digit hex color, or "none")`);
  }
  return `#${hex}`;
}

/** Resolve a 1-based slide selector into sorted 0-based slide indices. */
export function resolveSlides(spec: SlideSelector | undefined, count: number): number[] {
  if (spec === undefined) return Array.from({ length: count }, (_, i) => i);

  if (typeof spec === "number") {
    if (!Number.isInteger(spec) || spec < 1 || spec > count) {
      throw new Error(
        `Slide ${spec} is out of range — the deck has ${count} slide${count === 1 ? "" : "s"}`,
      );
    }
    return [spec - 1];
  }

  if (Array.isArray(spec)) {
    const picked = new Set<number>();
    for (const n of spec as readonly number[]) {
      if (!Number.isInteger(n) || n < 1 || n > count) {
        throw new Error(
          `Slide ${n} is out of range — the deck has ${count} slide${count === 1 ? "" : "s"}`,
        );
      }
      picked.add(n - 1);
    }
    if (picked.size === 0) throw new Error("No slides selected");
    return [...picked].sort((a, b) => a - b);
  }

  const picked = new Set<number>();
  for (const part of String(spec).split(",")) {
    const token = part.trim();
    if (!token) continue;

    const match = /^(\d+)(?:\s*-\s*(\d+))?$/.exec(token);
    if (!match) {
      throw new Error(`Invalid slide selector "${token}" (expected "3", "1-4" or "1,3,5")`);
    }
    const start = Number(match[1]);
    const end = match[2] ? Number(match[2]) : start;
    if (start < 1 || end < start) {
      throw new Error(
        `Invalid slide selector "${token}" (slides are 1-based; ranges run low→high)`,
      );
    }
    if (end > count) {
      throw new Error(
        `Slide ${end} is out of range — the deck has ${count} slide${count === 1 ? "" : "s"}`,
      );
    }
    for (let n = start; n <= end; n++) picked.add(n - 1);
  }

  if (picked.size === 0) throw new Error(`Slide selector "${spec}" selected no slides`);
  return [...picked].sort((a, b) => a - b);
}

/* ------------------------------------------------------------------ */
/*  Metadata                                                           */
/* ------------------------------------------------------------------ */

const EMU_PER_INCH = 914400;
const EMU_PER_POINT = 12700;
const PX_PER_INCH = 96;

/** A slide dimension in the units deck authors think in. */
export interface SlideSize {
  /** Raw OOXML English Metric Units — 1 inch = 914400 EMU. */
  emu: number;
  /** Points (1 inch = 72 pt); a 16:9 deck is 960 × 540. */
  pt: number;
  inch: number;
  cm: number;
  /** CSS px at 96 dpi — the `width` renderPptx needs for a 1:1 fit. */
  px: number;
}

export interface SlideMetadata {
  /** 1-based slide number. */
  slide: number;
  /** Title-placeholder text, else the largest-font text block on the slide. */
  title: string | null;
  /** Speaker notes, verbatim; null when the slide has none. */
  notes: string | null;
  /** Hidden slides still render on request, but are skipped in a slideshow. */
  hidden: boolean;
  /** Review comments anchored to the slide. */
  commentCount: number;
}

export interface PptxMetadata {
  /** 0 for a valid but empty presentation (no slides is not an error). */
  slideCount: number;
  slideWidth: SlideSize;
  slideHeight: SlideSize;
  /** slideWidth / slideHeight — 1.7778 for 16:9; 0 when the deck reports no size. */
  aspectRatio: number;
  slides: SlideMetadata[];
}

/** A text block competing for the slide title. */
export interface TitleCandidate {
  text: string;
  /** Font size in pt (largest run of the block). Higher wins. */
  fontSize: number;
}

/** Structural view of a parsed slide — just what metadata needs. */
export interface MetadataSlideInput {
  /**
   * Pre-resolved title (the browser entry resolves it from laid-out text runs).
   * `undefined` → derive from `elements`; `null` → the slide has no title.
   */
  title?: string | null;
  notes?: string | null;
  hidden?: boolean;
  comments?: readonly unknown[] | null;
  elements?: readonly MetadataElementInput[] | null;
}

export interface MetadataElementInput {
  /** Element kind: "shape", "table", "chart", "picture", "media". */
  type?: string;
  /** OOXML placeholder kind: "title", "ctrTitle", "body", ... */
  placeholderType?: string | null;
  textBody?: MetadataTextBodyInput | null;
}

export interface MetadataTextBodyInput {
  defaultFontSize?: number | null;
  paragraphs?: readonly MetadataParagraphInput[] | null;
}

export interface MetadataParagraphInput {
  defFontSize?: number | null;
  runs?: readonly MetadataRunInput[] | null;
}

export interface MetadataRunInput {
  type?: string;
  text?: string;
  fontSize?: number | null;
}

function round(value: number, digits: number): number {
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}

/** Convert an OOXML EMU length into pt / inch / cm / CSS px. */
function toSlideSize(emu: number): SlideSize {
  return {
    emu,
    pt: round(emu / EMU_PER_POINT, 3),
    inch: round(emu / EMU_PER_INCH, 3),
    cm: round(emu / (EMU_PER_INCH / 2.54), 3),
    px: round((emu / EMU_PER_INCH) * PX_PER_INCH, 3),
  };
}

function collapse(text: string): string {
  return text.replace(/\s+/g, " ").trim();
}

/** Pick the largest-font non-empty candidate; ties keep the earlier block. */
export function pickTitleText(candidates: readonly TitleCandidate[]): string | null {
  let best: TitleCandidate | null = null;
  for (const candidate of candidates) {
    const text = collapse(candidate.text);
    if (!text) continue;
    if (best === null || candidate.fontSize > best.fontSize) {
      best = { text, fontSize: candidate.fontSize };
    }
  }
  return best?.text ?? null;
}

function paragraphText(paragraph: MetadataParagraphInput): string {
  let text = "";
  for (const run of paragraph.runs ?? []) {
    if (typeof run.text === "string") text += run.text;
  }
  return collapse(text);
}

/** Largest explicit font size in the paragraph, falling back to inherited defaults. */
function paragraphFontSize(body: MetadataTextBodyInput, paragraph: MetadataParagraphInput): number {
  let size = paragraph.defFontSize ?? body.defaultFontSize ?? 0;
  for (const run of paragraph.runs ?? []) {
    size = Math.max(size, run.fontSize ?? 0);
  }
  return size;
}

const TITLE_PLACEHOLDERS = new Set(["title", "ctrTitle"]);

/** Title-placeholder text wins; otherwise the largest-font text block does. */
function slideTitle(slide: MetadataSlideInput): string | null {
  let placeholderTitle: string | null = null;
  const candidates: TitleCandidate[] = [];

  for (const element of slide.elements ?? []) {
    const body = element.textBody;
    if (!body) continue;
    const isTitlePlaceholder =
      typeof element.placeholderType === "string" &&
      TITLE_PLACEHOLDERS.has(element.placeholderType);

    for (const paragraph of body.paragraphs ?? []) {
      const text = paragraphText(paragraph);
      if (!text) continue;
      if (isTitlePlaceholder && placeholderTitle === null) placeholderTitle = text;
      candidates.push({ text, fontSize: paragraphFontSize(body, paragraph) });
    }
  }

  return placeholderTitle ?? pickTitleText(candidates);
}

function metadataNotes(notes: string | null | undefined): string | null {
  if (typeof notes !== "string") return null;
  const trimmed = notes.trim();
  return trimmed ? notes : null;
}

export interface MetadataInput {
  slideWidthEmu: number;
  slideHeightEmu: number;
  /** Slide count reported by the parser — cross-checked against `slides`. */
  slideCount?: number;
  /** Parsed slides, in deck order. */
  slides: readonly MetadataSlideInput[];
}

/** Assemble deck metadata from parsed slides (shared by the Node and browser entries). */
export function buildMetadata(input: MetadataInput): PptxMetadata {
  const { slideWidthEmu, slideHeightEmu, slides } = input;
  const slideCount = input.slideCount ?? slides.length;

  if (slides.length !== slideCount) {
    throw new Error(
      `Only ${slides.length} of ${slideCount} slides could be read — refusing to report partial metadata`,
    );
  }

  // An empty deck is not an error: report 0 slides. Its slide size is still
  // used when the file has one; a deck with no size at all reports zeros.
  const hasSize = slideWidthEmu > 0 && slideHeightEmu > 0;
  if (!hasSize && slideCount > 0) {
    throw new Error(
      `The presentation has no usable slide size (${slideWidthEmu}×${slideHeightEmu} EMU)`,
    );
  }

  return {
    slideCount,
    slideWidth: toSlideSize(hasSize ? slideWidthEmu : 0),
    slideHeight: toSlideSize(hasSize ? slideHeightEmu : 0),
    aspectRatio: hasSize ? round(slideWidthEmu / slideHeightEmu, 4) : 0,
    slides: slides.map((slide, index) => ({
      slide: index + 1,
      title: slide.title === undefined ? slideTitle(slide) : slide.title,
      notes: metadataNotes(slide.notes),
      hidden: Boolean(slide.hidden),
      commentCount: slide.comments?.length ?? 0,
    })),
  };
}

/* ------------------------------------------------------------------ */
/*  Pipeline                                                           */
/* ------------------------------------------------------------------ */

/**
 * Render a .pptx byte buffer to images using the given canvas backend.
 * `backend.open()` is always closed, whether rendering succeeds or throws.
 */
export async function renderWithBackend(
  backend: Backend,
  bytes: Uint8Array,
  options: RenderOptions = {},
): Promise<RenderedImage[]> {
  const width = options.width ?? DEFAULT_WIDTH;
  const dpr = options.dpr ?? DEFAULT_DPR;
  const quality = options.quality ?? DEFAULT_QUALITY;
  const gapCss = options.gap ?? DEFAULT_GAP;

  if (!Number.isFinite(width) || width <= 0) throw new Error(`Invalid width "${options.width}"`);
  if (!Number.isFinite(dpr) || dpr <= 0) throw new Error(`Invalid dpr "${options.dpr}"`);
  if (!Number.isFinite(quality) || quality < 1 || quality > 100) {
    throw new Error(`Invalid quality "${options.quality}" (expected 1-100)`);
  }
  if (!Number.isFinite(gapCss) || gapCss < 0) {
    throw new Error(`Invalid gap "${options.gap}" (expected 0 or a positive number of CSS px)`);
  }
  if (options.columns !== undefined && (!Number.isFinite(options.columns) || options.columns < 1)) {
    throw new Error(`Invalid columns "${options.columns}" (expected 1 or more)`);
  }

  const format = normalizeFormat(options.format);
  const gap = Math.round(gapCss * dpr);
  const warn = options.onWarning ?? ((message: string) => console.warn(message));

  const session = await backend.open(bytes, { cjkFallback: options.cjkFallback });

  try {
    const slideCount = session.slideCount;
    const indices = resolveSlides(options.slide, slideCount);

    // An empty deck has nothing to render. `long` still produces one blank
    // slide-sized page (a deck with nothing to show must not fail to render).
    if (indices.length === 0 && !options.long) return [];

    const aspect = session.slideHeight / session.slideWidth;
    const tileW = Math.round(width * dpr);
    const tileH = Math.round(width * aspect * dpr);

    /* ── One stitched image ─────────────────────────────────────── */
    if (options.long) {
      // One blank tile for an empty deck — never 0 rows, never `columns` of them.
      const columns = indices.length === 0 ? 1 : Math.max(1, Math.round(options.columns ?? 1));
      const rows = Math.max(1, Math.ceil(indices.length / columns));
      const totalW = columns * tileW + (columns - 1) * gap;
      const totalH = rows * tileH + (rows - 1) * gap;

      if (totalW > MAX_IMAGE_SIDE || totalH > MAX_IMAGE_SIDE) {
        throw new Error(
          `Long image would be ${totalW}×${totalH}px (limit ${MAX_IMAGE_SIDE}px per side). ` +
            `Lower dpr / width, or add columns.`,
        );
      }
      if (totalW > WARN_IMAGE_SIDE || totalH > WARN_IMAGE_SIDE) {
        warn(
          `Long image is ${totalW}×${totalH}px — large for sharing. Consider dpr 1 or columns 2.`,
        );
      }

      const sheet = backend.createCanvas(totalW, totalH);
      const ctx = sheet.getContext("2d");
      const background = normalizeBackground(options.bg ?? DEFAULT_BG);
      if (background === null && format === "jpeg") {
        throw new Error(`JPEG has no transparency — pass a bg color, or use format png / webp.`);
      }
      if (background) {
        ctx.fillStyle = background;
        ctx.fillRect(0, 0, totalW, totalH);
      }

      for (let slot = 0; slot < indices.length; slot++) {
        const tile = backend.createCanvas(tileW, tileH);
        await session.renderSlide(indices[slot]!, tile, { width, dpr });
        ctx.drawImage(
          tile,
          (slot % columns) * (tileW + gap),
          Math.floor(slot / columns) * (tileH + gap),
        );
      }

      const data = await backend.encode(sheet, format, quality);
      return [
        {
          data,
          format,
          width: totalW,
          height: totalH,
          slides: indices.map((index) => index + 1),
        },
      ];
    }

    /* ── One image per slide ────────────────────────────────────── */
    const images: RenderedImage[] = [];
    for (const index of indices) {
      const tile = backend.createCanvas(tileW, tileH);
      await session.renderSlide(index, tile, { width, dpr });
      const data = await backend.encode(tile, format, quality);
      images.push({
        data,
        format,
        width: tile.width,
        height: tile.height,
        slides: [index + 1],
      });
    }
    return images;
  } finally {
    await session.close();
  }
}

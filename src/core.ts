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
    if (slideCount <= 0) throw new Error("The presentation contains no slides");

    const indices = resolveSlides(options.slide, slideCount);
    const aspect = session.slideHeight / session.slideWidth;
    const tileW = Math.round(width * dpr);
    const tileH = Math.round(width * aspect * dpr);

    /* ── One stitched image ─────────────────────────────────────── */
    if (options.long) {
      const columns = Math.max(1, Math.round(options.columns ?? 1));
      const rows = Math.ceil(indices.length / columns);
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

#!/usr/bin/env node
/**
 * pptx-shot CLI
 *
 * Usage:
 *   pptx-shot deck.pptx                          # all slides → pptx-shot-out/slide-XX.jpg
 *   pptx-shot deck.pptx --long                   # one tall image
 *   pptx-shot deck.pptx -s 3 -o out/s3.png       # one slide
 *   pptx-shot deck.pptx -s 1-4 --long -o out.jpg # slides 1-4 as a long image
 *   pptx-shot mcp                                # MCP server (stdio)
 */

import arg from "arg";
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import {
  DEFAULT_FORMAT,
  extensionFor,
  normalizeFormat,
  type ImageFormat,
  type RenderedImage,
} from "./core.js";
import { renderPptx, type NodeRenderOptions } from "./node.js";

const require = createRequire(import.meta.url);
const { version } = require("../package.json") as { version: string };

const DEFAULT_OUT_DIR = "pptx-shot-out";

const CJK_VALUES = ["auto", "sc", "tc", "hk", "jp", "kr"] as const;
type Cjk = (typeof CJK_VALUES)[number];

interface CliOptions {
  input?: string;
  out?: string;
  slide?: string;
  width?: number;
  dpr?: number;
  format?: string;
  quality?: number;
  long?: boolean;
  columns?: number;
  gap?: number;
  bg?: string;
  font?: string[];
  cjk?: Cjk;
}

function parseCli(argv: string[]) {
  const args = arg(
    {
      "--input": String,
      "-i": "--input",
      "--out": String,
      "-o": "--out",
      "--slide": String,
      "-s": "--slide",
      "--width": Number,
      "-w": "--width",
      "--dpr": Number,
      "--format": String,
      "--quality": Number,
      "--long": Boolean,
      "--columns": Number,
      "--gap": Number,
      "--bg": String,
      "--font": [String],
      "--cjk": String,
      "--json": Boolean,
      "--help": Boolean,
      "-h": "--help",
      "--version": Boolean,
      "-V": "--version",
    },
    { argv },
  );

  if (args._.length > 1) {
    throw new Error(`Unexpected extra arguments: ${args._.slice(1).join(" ")}`);
  }

  const cjk = args["--cjk"] as Cjk | undefined;
  if (cjk && !CJK_VALUES.includes(cjk)) {
    throw new Error(`Invalid --cjk "${cjk}" (expected ${CJK_VALUES.join(", ")})`);
  }

  return {
    help: Boolean(args["--help"]),
    version: Boolean(args["--version"]),
    json: Boolean(args["--json"]),
    options: {
      input: args["--input"] ?? args._[0],
      out: args["--out"],
      slide: args["--slide"],
      width: args["--width"],
      dpr: args["--dpr"],
      format: args["--format"],
      quality: args["--quality"],
      long: Boolean(args["--long"]),
      columns: args["--columns"],
      gap: args["--gap"],
      bg: args["--bg"],
      font: args["--font"],
      cjk,
    } satisfies CliOptions,
  };
}

/* ------------------------------------------------------------------ */
/*  Paths                                                              */
/* ------------------------------------------------------------------ */

/** Image format implied by a file extension, or undefined for non-image paths. */
function formatFromExtension(file: string | undefined): ImageFormat | undefined {
  if (!file) return undefined;
  const ext = path.extname(file).slice(1).toLowerCase();
  if (ext === "png") return "png";
  if (ext === "jpg" || ext === "jpeg") return "jpeg";
  if (ext === "webp") return "webp";
  return undefined;
}

function hasImageExtension(file: string): boolean {
  return formatFromExtension(file) !== undefined;
}

interface WriteOptions {
  outAbs?: string;
  cwd: string;
  ext: string;
  long: boolean;
  deckName: string;
}

function writeImages(images: RenderedImage[], options: WriteOptions): string[] {
  const { outAbs, cwd, ext, long, deckName } = options;
  const outIsFile = outAbs !== undefined && hasImageExtension(outAbs);

  if (!long && outIsFile && images.length > 1) {
    throw new Error(
      `--out "${outAbs}" looks like an image file, but ${images.length} slides are selected. ` +
        `Pass a directory, select one slide with --slide, or use --long.`,
    );
  }

  const defaultDir = path.resolve(cwd, DEFAULT_OUT_DIR);
  const files: string[] = [];

  for (const image of images) {
    let file: string;
    if (long) {
      file = outIsFile ? outAbs! : path.join(outAbs ?? defaultDir, `${deckName}.long.${ext}`);
    } else if (outIsFile) {
      file = outAbs!;
    } else {
      const n = image.slides[0] ?? 0;
      file = path.join(outAbs ?? defaultDir, `slide-${String(n).padStart(2, "0")}.${ext}`);
    }
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, image.data);
    files.push(file);
  }

  return files;
}

/* ------------------------------------------------------------------ */
/*  Help                                                               */
/* ------------------------------------------------------------------ */

function printHelp(): void {
  console.log(`pptx-shot ${version} — render PowerPoint (.pptx) slides to images

Usage:
  pptx-shot <deck.pptx> [options]
  pptx-shot mcp                       Start the MCP server (stdio)

Options:
  -i, --input <file>      .pptx to render (same as the positional argument)
  -o, --out <path>        Output file (single image) or directory (multiple slides)
                          (default: ${DEFAULT_OUT_DIR}/)
  -s, --slide <spec>      1-based selector: "3" | "1-4" | "1,3,5" (default: all slides)
  -w, --width <px>        CSS width of one slide (default: 1280)
      --dpr <n>           Device pixel ratio / scale (default: 2 → 2560px wide slides)
      --format <fmt>      jpeg | png | webp (default: jpeg, or the --out file extension)
      --quality <n>       JPEG / WebP quality 1-100 (default: 90)
      --long              Stitch the selected slides into one image
      --columns <n>       Columns in the long image (default: 1 = vertical stack)
      --gap <px>          Gap between slides in the long image, CSS px (default: 24)
      --bg <hex>          Long-image background, hex without "#" (default: FFFFFF; "none" = transparent)
      --font <file>       Extra font file (.ttf/.otf/.woff) to register (repeatable)
      --cjk <lang>        CJK fallback: auto | sc | tc | hk | jp | kr (default: auto)
      --json              Print machine-readable output
  -V, --version           Print the version
  -h, --help              Show this help

Examples:
  pptx-shot deck.pptx                          # all slides → ${DEFAULT_OUT_DIR}/slide-XX.jpg
  pptx-shot deck.pptx --long                   # one tall image
  pptx-shot deck.pptx -s 3 -o out/s3.png       # one slide as PNG
  pptx-shot deck.pptx -s 1-4 --long -o out.jpg # slides 1-4 as a long image
  pptx-shot mcp                                # MCP server over stdio
`);
}

/* ------------------------------------------------------------------ */
/*  Main                                                               */
/* ------------------------------------------------------------------ */

async function main(): Promise<void> {
  const argv = process.argv.slice(2);

  // `mcp` is a subcommand, not a .pptx path — intercept before arg parses it.
  if (argv[0] === "mcp" || argv[0] === "--mcp") {
    const { runMcpServer } = await import("./mcp.js");
    await runMcpServer();
    return;
  }

  let parsed: ReturnType<typeof parseCli>;
  try {
    parsed = parseCli(argv);
  } catch (err) {
    console.error(`✖ ${err instanceof Error ? err.message : String(err)}`);
    console.error("Run with --help for usage.");
    process.exit(1);
  }

  if (parsed.help) {
    printHelp();
    return;
  }
  if (parsed.version) {
    console.log(version);
    return;
  }

  const cwd = process.cwd();
  const opts = parsed.options;

  try {
    if (!opts.input) {
      throw new Error("Missing input .pptx — pass a path, e.g. `pptx-shot deck.pptx`");
    }
    const inputAbs = path.resolve(cwd, opts.input);
    if (!fs.existsSync(inputAbs)) {
      throw new Error(`PPTX not found: ${inputAbs}`);
    }

    const outAbs = opts.out ? path.resolve(cwd, opts.out) : undefined;

    const explicitFormat = opts.format ? normalizeFormat(opts.format) : undefined;
    const outFormat = formatFromExtension(outAbs);
    if (explicitFormat && outFormat && explicitFormat !== outFormat) {
      throw new Error(
        `--format ${explicitFormat} does not match the --out extension "${path.extname(outAbs!)}"`,
      );
    }
    const format = explicitFormat ?? outFormat ?? DEFAULT_FORMAT;
    const ext = extensionFor(format);
    const long = Boolean(opts.long);

    const renderOptions: NodeRenderOptions = {
      width: opts.width,
      dpr: opts.dpr,
      format,
      quality: opts.quality,
      slide: opts.slide,
      long,
      columns: opts.columns,
      gap: opts.gap,
      bg: opts.bg,
      cjkFallback: opts.cjk,
      fonts: opts.font,
      onWarning: (message) => console.error(`⚠ ${message}`),
    };

    const bytes = new Uint8Array(fs.readFileSync(inputAbs));
    const images = await renderPptx(bytes, renderOptions);
    const files = writeImages(images, {
      outAbs,
      cwd,
      ext,
      long,
      deckName: path.basename(inputAbs, path.extname(inputAbs)),
    });

    if (parsed.json) {
      console.log(
        JSON.stringify(
          {
            images: images.map((image, index) => ({
              file: files[index],
              width: image.width,
              height: image.height,
              slides: image.slides,
            })),
          },
          null,
          2,
        ),
      );
    } else {
      images.forEach((image, index) => {
        const rel = path.relative(cwd, files[index]!);
        console.log(`✔ ${rel}  ${image.width}×${image.height}  (slide ${image.slides.join(", ")})`);
      });
    }
  } catch (err) {
    const error = err instanceof Error ? err : new Error(String(err));
    console.error("✖ Failed to screenshot PPTX");
    console.error("  Error:", error.message);
    if (error.stack) console.error("  Stack:", error.stack);
    process.exit(1);
  }
}

await main();

/**
 * pptx-shot — MCP server (stdio).
 *
 * Two tools:
 * - `render_pptx`: give it a .pptx path and get the slides back as MCP image
 *   content, so a multimodal agent can look at the real output instead of
 *   guessing from source coordinates.
 * - `get_pptx_metadata`: slide size, slide count, and per-slide title / notes /
 *   hidden flag — no rendering, so it is cheap enough to call first.
 *
 * stdout belongs to the JSON-RPC transport here — never console.log in this file.
 */

import { readFile } from "node:fs/promises";
import path from "node:path";
import { createRequire } from "node:module";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { z } from "zod";
import { mimeTypeFor } from "./core.js";
import { getPptxMetadata, renderPptx } from "./node.js";

const require = createRequire(import.meta.url);
const { version } = require("../package.json") as { version: string };

export function createMcpServer(): McpServer {
  const server = new McpServer({ name: "pptx-shot", version });

  server.registerTool(
    "render_pptx",
    {
      title: "Render PPTX to images",
      description:
        "Rasterize slides of a PowerPoint (.pptx) file to images and return them as image content. " +
        "Use it to actually look at a deck (layout, overflow, contrast) instead of guessing from source. " +
        "Returns one image per selected slide, or one stitched long image when `long` is true. " +
        "Fonts: pass `fonts` to register the deck's .ttf/.otf/.woff files, or text metrics will not match the design.",
      inputSchema: {
        input: z
          .string()
          .describe("Path to the .pptx file (absolute, or relative to the server working directory)"),
        slide: z
          .union([z.string(), z.number(), z.array(z.number().int())])
          .optional()
          .describe('1-based slide selector: "3", "1-4", "1,3,5", or [1, 3]. Default: all slides.'),
        width: z
          .number()
          .positive()
          .optional()
          .describe("CSS width of one slide in px (default 1280)"),
        dpr: z.number().positive().optional().describe("Device pixel ratio / scale (default 2)"),
        format: z.enum(["png", "jpeg", "webp"]).optional().describe("Image format (default jpeg)"),
        quality: z
          .number()
          .min(1)
          .max(100)
          .optional()
          .describe("JPEG / WebP quality 1-100 (default 90)"),
        long: z.boolean().optional().describe("Stitch the selected slides into one image"),
        columns: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe("Columns in the long image (default 1 = vertical stack)"),
        gap: z
          .number()
          .min(0)
          .optional()
          .describe("Gap between slides in the long image, CSS px (default 24)"),
        bg: z
          .string()
          .optional()
          .describe('Long-image background: hex without "#", or "none" (default FFFFFF)'),
        fonts: z
          .array(z.string())
          .optional()
          .describe("Font files (.ttf/.otf/.woff) to register before rendering"),
        cjkFallback: z
          .enum(["auto", "sc", "tc", "hk", "jp", "kr"])
          .optional()
          .describe("CJK fallback language (default auto)"),
      },
    },
    async (args): Promise<CallToolResult> => {
      try {
        const inputPath = path.resolve(args.input);
        const bytes = new Uint8Array(await readFile(inputPath));

        const images = await renderPptx(bytes, {
          width: args.width,
          dpr: args.dpr,
          format: args.format,
          quality: args.quality,
          slide: args.slide,
          long: args.long,
          columns: args.columns,
          gap: args.gap,
          bg: args.bg,
          cjkFallback: args.cjkFallback,
          fonts: args.fonts,
          onWarning: (message) => console.error(`⚠ ${message}`),
        });

        const content: CallToolResult["content"] = images.map((image) => ({
          type: "image" as const,
          data: Buffer.from(image.data).toString("base64"),
          mimeType: mimeTypeFor(image.format),
        }));

        content.push({
          type: "text",
          text: JSON.stringify(
            {
              images: images.map((image) => ({
                width: image.width,
                height: image.height,
                slides: image.slides,
                format: image.format,
                bytes: image.data.byteLength,
              })),
            },
            null,
            2,
          ),
        });

        return { content };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return {
          content: [{ type: "text", text: `pptx-shot failed: ${message}` }],
          isError: true,
        };
      }
    },
  );

  server.registerTool(
    "get_pptx_metadata",
    {
      title: "Read PPTX metadata",
      description:
        "Read a PowerPoint (.pptx) file's metadata without rendering: slide size (EMU / pt / inch / cm / px), " +
        "aspect ratio, slide count, and per-slide title, speaker notes text, hidden flag and comment count. " +
        "Cheap — call it before render_pptx to learn the deck's shape, or to read the speaker notes.",
      inputSchema: {
        input: z
          .string()
          .describe("Path to the .pptx file (absolute, or relative to the server working directory)"),
      },
    },
    async (args): Promise<CallToolResult> => {
      try {
        const inputPath = path.resolve(args.input);
        const bytes = new Uint8Array(await readFile(inputPath));
        const metadata = await getPptxMetadata(bytes);
        return {
          content: [{ type: "text", text: JSON.stringify(metadata, null, 2) }],
        };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return {
          content: [{ type: "text", text: `pptx-shot failed: ${message}` }],
          isError: true,
        };
      }
    },
  );

  return server;
}

/** Start the MCP server on stdio. */
export async function runMcpServer(): Promise<void> {
  const server = createMcpServer();
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

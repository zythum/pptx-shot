import { renderPptx } from "pptx-shot/browser";

declare global {
  interface Window {
    __result?: unknown;
  }
}

(async () => {
  try {
    const response = await fetch("/deck.pptx");
    const bytes = new Uint8Array(await response.arrayBuffer());

    const images = await renderPptx(bytes, {
      slide: "1",
      width: 480,
      dpr: 1,
      format: "png",
    });

    const first = images[0]!;

    // Decode the PNG and sample a grid of pixels so a blank canvas cannot pass.
    const bitmap = await createImageBitmap(new Blob([first.data], { type: "image/png" }));
    const probe = new OffscreenCanvas(bitmap.width, bitmap.height);
    const probeCtx = probe.getContext("2d")!;
    probeCtx.drawImage(bitmap, 0, 0);
    const pixels = probeCtx.getImageData(0, 0, bitmap.width, bitmap.height).data;
    const colors = new Set<string>();
    for (let i = 0; i < pixels.length; i += 4 * 97) {
      colors.add(`${pixels[i]},${pixels[i + 1]},${pixels[i + 2]}`);
    }

    window.__result = {
      ok: true,
      count: images.length,
      width: first.width,
      height: first.height,
      format: first.format,
      slides: first.slides,
      bytes: first.data.byteLength,
      signature: Array.from(first.data.slice(0, 8)), // PNG magic
      distinctColors: colors.size,
    };
  } catch (err) {
    window.__result = {
      ok: false,
      error: err instanceof Error ? `${err.message}\n${err.stack ?? ""}` : String(err),
    };
  }
})();

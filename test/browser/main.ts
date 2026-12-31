import { getPptxMetadata, renderPptx } from "pptx-shot/browser";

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

    const meta = await getPptxMetadata(bytes);

    // The browser entry picks the title by font size only (no placeholder info),
    // so on deck-edits.pptx — where slide 1's title placeholder is the 18pt
    // subtitle and a 36pt block also exists — it must NOT pick the placeholder.
    const editsBytes = new Uint8Array(await (await fetch("/deck-edits.pptx")).arrayBuffer());
    const edits = await getPptxMetadata(editsBytes);

    // An empty deck (no slides) must resolve, not throw.
    const emptyBytes = new Uint8Array(await (await fetch("/deck-empty.pptx")).arrayBuffer());
    const empty = await getPptxMetadata(emptyBytes);
    const emptyImages = await renderPptx(emptyBytes, { width: 480, dpr: 1, format: "png" });
    const emptyLong = await renderPptx(emptyBytes, {
      long: true,
      width: 480,
      dpr: 1,
      format: "png",
    });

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
      meta: {
        slideCount: meta.slideCount,
        slideWidthInch: meta.slideWidth.inch,
        slideHeightInch: meta.slideHeight.inch,
        aspectRatio: meta.aspectRatio,
        titles: meta.slides.map((slide) => slide.title),
        notesHasHook: (meta.slides[0]?.notes ?? "").includes("[Hook]"),
        hidden: meta.slides[0]?.hidden,
        commentCount: meta.slides[0]?.commentCount,
      },
      edits: {
        title: edits.slides[0]?.title,
        commentCount: edits.slides[0]?.commentCount,
        hidden: edits.slides[1]?.hidden,
        slide3Hidden: edits.slides[2]?.hidden,
      },
      empty: {
        slideCount: empty.slideCount,
        slides: empty.slides.length,
        slideWidthInch: empty.slideWidth.inch,
        rendered: emptyImages.length,
        long: {
          count: emptyLong.length,
          slides: emptyLong[0]?.slides ?? null,
          width: emptyLong[0]?.width ?? null,
          height: emptyLong[0]?.height ?? null,
        },
      },
    };
  } catch (err) {
    window.__result = {
      ok: false,
      error: err instanceof Error ? `${err.message}\n${err.stack ?? ""}` : String(err),
    };
  }
})();

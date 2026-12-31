/**
 * Browser smoke test for `pptx-shot/browser`.
 *
 * Starts a Vite dev server for test/browser, opens it in the system Chrome via
 * playwright-core, and checks that `renderPptx` returns a real PNG.
 *
 * Run with: npm run test:browser
 */
import { fileURLToPath } from "node:url";
import path from "node:path";
import { createServer } from "vite";
import { chromium } from "playwright-core";

const here = path.dirname(fileURLToPath(import.meta.url));
const PNG_SIGNATURE = [137, 80, 78, 71, 13, 10, 26, 10];

const server = await createServer({
  configFile: path.join(here, "vite.config.ts"),
  logLevel: "error",
  server: { port: 0, strictPort: false },
});

let browser;
try {
  await server.listen();
  const port = server.httpServer?.address()?.port;
  if (!port) throw new Error("Vite dev server did not expose a port");
  const url = `http://localhost:${port}/`;

  browser = await chromium.launch({ channel: "chrome", headless: true });
  const page = await browser.newPage();
  page.on("console", (message) => console.log(`[browser] ${message.type()}: ${message.text()}`));
  page.on("pageerror", (error) => console.error(`[pageerror] ${error.message}`));

  await page.goto(url);
  await page.waitForFunction(() => window.__result !== undefined, null, { timeout: 120_000 });
  const result = await page.evaluate(() => window.__result);

  console.log(JSON.stringify(result, null, 2));

  if (!result?.ok) {
    throw new Error(`renderPptx failed in the browser:\n${result?.error ?? "unknown error"}`);
  }
  if (result.width !== 480 || result.height !== 270) {
    throw new Error(`Unexpected image size ${result.width}x${result.height} (expected 480x270)`);
  }
  if (result.format !== "png") throw new Error(`Unexpected format ${result.format}`);
  if (JSON.stringify(result.slides) !== "[1]") throw new Error(`Unexpected slides ${result.slides}`);
  if (JSON.stringify(result.signature) !== JSON.stringify(PNG_SIGNATURE)) {
    throw new Error(`Output is not a PNG: signature ${result.signature}`);
  }
  if (result.distinctColors < 5) {
    throw new Error(`Rendered image looks blank (${result.distinctColors} distinct colors)`);
  }

  const meta = result.meta;
  if (!meta) throw new Error("getPptxMetadata returned nothing");
  if (meta.slideCount !== 8) throw new Error(`Unexpected slideCount ${meta.slideCount}`);
  if (meta.slideWidthInch !== 13.333 || meta.slideHeightInch !== 7.5) {
    throw new Error(`Unexpected slide size ${meta.slideWidthInch}x${meta.slideHeightInch} in`);
  }
  if (meta.aspectRatio !== 1.7778) throw new Error(`Unexpected aspectRatio ${meta.aspectRatio}`);
  if (meta.titles[0] !== "Getting Started with pptxgen-ts-starter") {
    throw new Error(`Unexpected slide 1 title "${meta.titles[0]}"`);
  }
  if (!meta.notesHasHook) throw new Error("Slide 1 notes did not come back from the browser");
  if (meta.hidden !== false || meta.commentCount !== 0) {
    throw new Error(
      `Unexpected slide 1 flags hidden=${meta.hidden} commentCount=${meta.commentCount}`,
    );
  }

  // deck-edits.pptx: the browser picks the title by font size (36pt block), not
  // the 18pt title placeholder the Node entry honours — that divergence is the
  // documented behaviour, so pin it here.
  const edits = result.edits;
  if (!edits) throw new Error("deck-edits.pptx metadata missing");
  if (edits.title !== "Getting Started with pptxgen-ts-starter") {
    throw new Error(`Unexpected deck-edits title "${edits.title}"`);
  }
  if (edits.commentCount !== 2) throw new Error(`Unexpected commentCount ${edits.commentCount}`);
  if (edits.hidden !== true) throw new Error(`Slide 2 should be hidden, got ${edits.hidden}`);
  if (edits.slide3Hidden !== false) {
    throw new Error(`Slide 3 should not be hidden, got ${edits.slide3Hidden}`);
  }

  // An empty deck (0 slides) must resolve rather than throw.
  if (!result.empty) throw new Error("empty deck metadata missing");
  if (result.empty.slideCount !== 0 || result.empty.slides !== 0) {
    throw new Error(
      `Empty deck should report 0 slides, got ${result.empty.slideCount}/${result.empty.slides}`,
    );
  }
  if (result.empty.slideWidthInch !== 13.333) {
    throw new Error(`Empty deck slide width should still be 13.333in, got ${result.empty.slideWidthInch}`);
  }
  if (result.empty.rendered !== 0) {
    throw new Error(`Empty deck should render 0 images, got ${result.empty.rendered}`);
  }
  const blank = result.empty.long;
  if (blank.count !== 1) throw new Error(`Empty deck + long should give 1 blank page, got ${blank.count}`);
  if (JSON.stringify(blank.slides) !== "[]") {
    throw new Error(`Blank page should list no slides, got ${JSON.stringify(blank.slides)}`);
  }
  if (blank.width !== 480 || blank.height !== 270) {
    throw new Error(`Blank page should be 480x270, got ${blank.width}x${blank.height}`);
  }

  console.log("✔ browser smoke passed");
} finally {
  await browser?.close();
  await server.close();
}

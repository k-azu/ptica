// 描画比較と行高の回帰テストで同じブラウザ環境を使う。
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import { chromium, type Page } from "playwright";

const here = fileURLToPath(new URL(".", import.meta.url));

/** 検証ではなく資料を生成するCLI用。検証側はランナーが所有するpageをpreparePageに渡す。 */
export async function openPage(width = 1280): Promise<{ page: Page; close: () => Promise<void> }> {
  const browser = await chromium.launch({ env: { ...process.env, FONTCONFIG_FILE: resolve(here, "fonts.conf") } });
  try {
    const page = await browser.newPage({ deviceScaleFactor: 1 });
    await preparePage(page, width);
    return { page, close: () => browser.close() };
  } catch (error) {
    await browser.close();
    throw error;
  }
}

export async function preparePage(page: Page, width = 1280): Promise<void> {
  await page.setViewportSize({ width, height: 800 });
  const bundle = await build({
    entryPoints: [resolve(here, "page.ts")],
    bundle: true,
    format: "esm",
    platform: "browser",
    write: false,
    logLevel: "error",
  });
  const worker = readFileSync(fileURLToPath(import.meta.resolve("pdfjs-dist/build/pdf.worker.mjs")));
  await page.route("http://cupptx.local/**", (route) => {
    const path = new URL(route.request().url()).pathname;
    if (path === "/page.js") return route.fulfill({ contentType: "text/javascript", body: bundle.outputFiles[0]!.text });
    if (path === "/pdf.worker.mjs") return route.fulfill({ contentType: "text/javascript", body: worker });
    return route.fulfill({
      contentType: "text/html",
      body:
        '<!doctype html><meta charset="utf-8"><style>' +
        `body{margin:0;background:#fff}.cx-slide{break-after:page}@media print{.cx-slide{display:inline-block;vertical-align:top}}@page{size:${width}px auto;margin:0}` +
        '</style><script type="module" src="/page.js"></script>',
    });
  });
  await page.goto("http://cupptx.local/");
  await page.waitForFunction(() => "cupptx" in window);
}

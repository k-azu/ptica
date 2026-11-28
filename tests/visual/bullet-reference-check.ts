import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { PNG } from "pngjs";
import type { Deck } from "../../packages/extension-office/src/model.ts";
import { checkArgs, measurementFonts, test } from "../playwright/fixtures.ts";
import { preparePage } from "./browser.ts";
import { assertRequiredFonts, fileFontMetrics, fontEnvironment, hash } from "./environment.ts";

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });
test("bullet-reference-check", async ({ page }) => {
  // 黒丸はページ全体の画像差分では見逃しやすいため、黒画素の外接矩形と本文までの間隔を個別に比較する。
  // pnpm browser-check bullet-reference-check <deck.ts> <PowerPoint.pdf> <outDir> [--markers-only]

  const [modulePath, pdfPath, output] = checkArgs();
  assert.ok(modulePath && pdfPath && output, "deck.ts・参照PDF・出力先を指定してください");
  const markersOnly = checkArgs().includes("--markers-only");
  const { deck, requiredFonts = [] } = (await import(pathToFileURL(resolve(modulePath)).href)) as { deck: Deck; requiredFonts?: string[] };
  const config = resolve("tests/visual/fonts.conf");
  const fonts = fontEnvironment(deck, config);
  assertRequiredFonts(fonts, [...requiredFonts, "Wingdings"]);
  const metrics = fileFontMetrics(deck, config);
  const pdfBytes = readFileSync(pdfPath);
  const width = 5120;
  const factor = 4;
  const tolerance = 0.5;
  mkdirSync(output, { recursive: true });
  interface Rect {
    x: number;
    y: number;
    width: number;
    height: number;
  }
  function ink(png: PNG, roi: Rect) {
    let left = Infinity,
      top = Infinity,
      right = -Infinity,
      bottom = -Infinity;
    for (let y = Math.max(0, Math.floor(roi.y)); y < Math.min(png.height, Math.ceil(roi.y + roi.height)); y++) {
      for (let x = Math.max(0, Math.floor(roi.x)); x < Math.min(png.width, Math.ceil(roi.x + roi.width)); x++) {
        const i = (y * png.width + x) * 4;
        if (png.data[i]! + png.data[i + 1]! + png.data[i + 2]! >= 384) continue;
        left = Math.min(left, x);
        right = Math.max(right, x);
        top = Math.min(top, y);
        bottom = Math.max(bottom, y);
      }
    }
    assert.ok(Number.isFinite(left), "計測領域に黒画素がありません");
    return {
      left: left / factor,
      top: top / factor,
      right: (right + 1) / factor,
      width: (right - left + 1) / factor,
      height: (bottom - top + 1) / factor,
    };
  }
  await preparePage(page, width);
  const pdf = await page.evaluate(async ({ data, width }) => window.cupptx.renderPdf(data, width), { data: [...pdfBytes], width });
  await page.evaluate(async ({ deck, width, metrics }) => window.cupptx.renderDeck(deck, {}, width, metrics), { deck, width, metrics });
  assert.equal(await page.locator(".cx-slide").count(), pdf.length, "ページ数の一致");
  const results = [];
  for (const [index, ref] of pdf.entries()) {
    const slide = page.locator(".cx-slide").nth(index);
    const dom = await slide.evaluate((slide) => {
      const origin = slide.getBoundingClientRect();
      return [...slide.querySelectorAll<HTMLElement>(".cx-bullet")]
        .filter(
          (marker) => /^"?wingdings"?\s*(?:,|$)/iu.test(marker.style.fontFamily) && ["l", "\uf06c"].includes(marker.textContent ?? ""),
        )
        .map((marker) => {
          const p = marker.closest(".cx-p")!;
          const runs = [...p.querySelectorAll<HTMLElement>(".cx-run:not([data-end])")];
          const rects = runs.map((r) => r.getBoundingClientRect());
          const x = Math.min(...rects.map((r) => r.left));
          const y = Math.min(...rects.map((r) => r.top));
          const bottom = Math.max(...rects.map((r) => r.bottom));
          const m = marker.getBoundingClientRect();
          return {
            text: runs.map((r) => r.textContent).join(""),
            marker: { x: m.x - origin.x, y: y - origin.y, width: x - m.x, height: bottom - y },
            body: { x: x - origin.x, y: y - origin.y, width: Math.max(...rects.map((r) => r.right)) - x, height: bottom - y },
          };
        });
    });
    const screenshot = await slide.screenshot();
    const reference = Buffer.from(ref.png.split(",")[1]!, "base64");
    writeFileSync(resolve(output, `web-${index + 1}.png`), screenshot);
    writeFileSync(resolve(output, `reference-${index + 1}.png`), reference);
    const web = PNG.sync.read(screenshot),
      pp = PNG.sync.read(reference);
    const markers = ref.items.filter((item) => item.text === "⚫");
    assert.equal(dom.length, markers.length, "黒丸の個数の一致");
    const rows = dom.map((line, i) => {
      const m = markers[i]!;
      const bodyItems = ref.items.filter((item) => item.text !== "⚫" && Math.abs(item.y - m.y) < 2 && item.x > m.x);
      assert.equal(line.text, bodyItems.map((item) => item.text).join(""), "比較する本文の一致");
      const first = bodyItems[0]!;
      const refBody = {
        x: first.x,
        y: m.y - m.height,
        width: Math.max(...bodyItems.map((item) => item.x + item.width)) - first.x,
        height: m.height * 1.4,
      };
      const webMarker = ink(web, line.marker),
        pdfMarker = ink(pp, { ...refBody, x: m.x, width: first.x - m.x });
      const webBody = ink(web, line.body),
        pdfBody = ink(pp, refBody);
      const delta = {
        diameterX: webMarker.width - pdfMarker.width,
        diameterY: webMarker.height - pdfMarker.height,
        gap: webBody.left - webMarker.right - (pdfBody.left - pdfMarker.right),
        relativeTop: webMarker.top - webBody.top - (pdfMarker.top - pdfBody.top),
      };
      const positionDelta = {
        markerX: webMarker.left - pdfMarker.left,
        markerY: webMarker.top - pdfMarker.top,
        bodyX: webBody.left - pdfBody.left,
        bodyY: webBody.top - pdfBody.top,
      };
      return {
        text: line.text,
        web: { marker: webMarker, body: webBody },
        powerpoint: { marker: pdfMarker, body: pdfBody },
        delta,
        positionDelta,
        markerPass: Object.values(delta).every((v) => Math.abs(v) <= tolerance),
        positionPass: Object.values(positionDelta).every((v) => Math.abs(v) <= tolerance),
      };
    });
    assert.ok(rows.length, "比較対象の黒丸がありません");
    results.push({ page: index + 1, rows });
  }
  const rows = results.flatMap((r) => r.rows);
  const report = {
    unit: "幅1280pxでのpx",
    rasterWidth: width,
    threshold: 128,
    tolerance,
    markersOnly,
    referenceSha256: hash(pdfBytes),
    fonts,
    markerPass: rows.every((r) => r.markerPass),
    positionPass: rows.every((r) => r.positionPass),
    results,
  };
  writeFileSync(resolve(output, "report.json"), `${JSON.stringify(report, null, 2)}\n`);
  const images = results
    .map(
      ({ page }) =>
        `<h2>ページ ${page}</h2><div><img src="reference-${page}.png" alt="PowerPoint"><img src="web-${page}.png" alt="Web"></div>`,
    )
    .join("");
  writeFileSync(
    resolve(output, "report.html"),
    `<!doctype html><meta charset="utf-8"><title>黒丸の比較</title><style>body{font:16px sans-serif}div{display:flex}img{width:50%;object-fit:contain}pre{white-space:pre-wrap}</style><h1>左: PowerPoint / 右: Web</h1><p>黒丸の寸法・間隔: ${report.markerPass ? "合格" : "不一致"} / 絶対位置: ${report.positionPass ? "合格" : "不一致"}</p>${images}<pre>${JSON.stringify(report, null, 2).replaceAll("&", "&amp;").replaceAll("<", "&lt;")}</pre>`,
  );
  console.log(JSON.stringify({ markerPass: report.markerPass, positionPass: report.positionPass, output }));
  assert.ok(
    report.markerPass && (markersOnly || report.positionPass),
    "参照PDFとの寸法・配置に差があります。report.jsonを確認してください",
  );
});

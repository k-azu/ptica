import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { PNG } from "pngjs";
import { exportPptx } from "../../packages/extension-office/src/pptx.ts";
import { checkArgs, measurementFonts, test } from "../playwright/fixtures.ts";
import { preparePage } from "./browser.ts";
import { cases, deck, requiredFonts } from "./bullet-indent-deck.ts";
import { assertSameSize, comparePixels } from "./compare.ts";
import { assertRequiredFonts, fileFontMetrics, fontEnvironment, hash } from "./environment.ts";

interface Line {
  text: string;
  x: number;
  y: number;
  firstWidth: number;
  height: number;
}
interface Reference {
  kind: string;
  pptxSha256: string;
  width: number;
  height: number;
  slides: { page: number; file: string; shapes: { name: string; lines: Line[] }[] }[];
}
interface Rect {
  left: number;
  top: number;
  right: number;
  bottom: number;
}
function ink(png: PNG, rect: Rect): Rect {
  const result = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
  for (let y = Math.max(0, Math.floor(rect.top)); y < Math.min(png.height, Math.ceil(rect.bottom)); y++)
    for (let x = Math.max(0, Math.floor(rect.left)); x < Math.min(png.width, Math.ceil(rect.right)); x++) {
      const i = (y * png.width + x) * 4;
      if (png.data[i]! + png.data[i + 1]! + png.data[i + 2]! >= 384) continue;
      result.left = Math.min(result.left, x);
      result.top = Math.min(result.top, y);
      result.right = Math.max(result.right, x + 1);
      result.bottom = Math.max(result.bottom, y + 1);
    }
  assert.ok(Object.values(result).every(Number.isFinite), "計測範囲に記号または本文がありません");
  return result;
}
function glyph(png: PNG, rect: Rect, cutoff: number): PNG {
  const out = new PNG({ width: rect.right - rect.left, height: rect.bottom - rect.top });
  out.data.fill(255);
  for (let y = 0; y < out.height; y++)
    for (let x = 0; x < out.width; x++) {
      const px = rect.left + x,
        py = rect.top + y;
      if (px < 0 || px >= png.width || py < 0 || py >= png.height || px >= cutoff) continue;
      out.data.set(png.data.subarray((py * png.width + px) * 4, (py * png.width + px) * 4 + 4), (y * out.width + x) * 4);
    }
  return out;
}
// ラスタライザ間の輪郭の差は1画素以内で比較する。空白面積で差分率を薄めない。
function unmatchedInk(a: PNG, b: PNG): number {
  const dark = (png: PNG, x: number, y: number) => {
    if (x < 0 || y < 0 || x >= png.width || y >= png.height) return false;
    const i = (y * png.width + x) * 4;
    return png.data[i]! + png.data[i + 1]! + png.data[i + 2]! < 384;
  };
  const unmatched = (source: PNG, target: PNG) => {
    let count = 0;
    for (let y = 0; y < source.height; y++)
      for (let x = 0; x < source.width; x++) {
        if (!dark(source, x, y)) continue;
        let found = false;
        for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) found ||= dark(target, x + dx, y + dy);
        if (!found) count++;
      }
    return count;
  };
  return unmatched(a, b) + unmatched(b, a);
}
const difference = (a: Rect, b: Rect) => Math.max(...(Object.keys(a) as (keyof Rect)[]).map((key) => Math.abs(a[key] - b[key])));
const normalize = (text: string) => text.replace(/\s+/gu, " ").trim();

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });
test("bullet-indent-check", async ({ page }) => {
  test.setTimeout(300_000);
  // pnpm browser-check bullet-indent-check <PowerPointのPNG出力先> <比較結果の保存先>
  const [referenceDirectory, output] = checkArgs();
  assert.ok(referenceDirectory && output, "PowerPointのPNG出力先と比較結果の保存先を指定してください");
  const reference = JSON.parse(readFileSync(resolve(referenceDirectory, "positions.json"), "utf8").replace(/^\uFEFF/u, "")) as Reference;
  assert.equal(reference.kind, "powerpoint-slide-export-png", "PowerPointのPNG出力を比較基準にしてください");
  assert.equal(reference.pptxSha256, hash(exportPptx(deck).data), "基準PNGと比較するPPTXが異なります");
  assert.equal(reference.slides.length, deck.slides.length, "基準PNGのスライド数が異なります");
  const fonts = fontEnvironment(deck, resolve("tests/visual/fonts.conf"));
  assertRequiredFonts(fonts, requiredFonts);
  const metrics = fileFontMetrics(deck, resolve("tests/visual/fonts.conf"));
  await preparePage(page, reference.width);
  const layout = await page.evaluate(async ({ deck, metrics, width }) => window.cupptx.renderDeck(deck, {}, width, metrics), {
    deck,
    metrics,
    width: reference.width,
  });
  mkdirSync(output, { recursive: true });
  const results = [];
  const pngs = [];
  for (const [index, slide] of reference.slides.entries()) {
    assert.equal(slide.file, `slide-${index + 1}.png`, "基準PNGのファイル名が不正です");
    const bytes = readFileSync(resolve(referenceDirectory, slide.file));
    const referencePng = PNG.sync.read(bytes);
    const screenshot = await page.locator(".cx-slide").nth(index).screenshot();
    const oursPng = PNG.sync.read(screenshot);
    assertSameSize([oursPng.width, oursPng.height], [referencePng.width, referencePng.height], "PNGの寸法");
    assertSameSize([reference.width, reference.height], [referencePng.width, referencePng.height], "基準PNGの解像度");
    writeFileSync(resolve(output, `ours-${index + 1}.png`), screenshot);
    writeFileSync(resolve(output, `reference-${index + 1}.png`), bytes);
    pngs.push({ file: slide.file, sha256: hash(bytes) });
    for (const c of cases.filter((c) => c.page === index)) {
      const expected = slide.shapes.find((shape) => shape.name === `TextBox ${c.id}`)?.lines;
      const actual = layout[index]!.find((box) => box.elementId === c.id)?.paragraphs[0];
      assert.ok(actual?.length && expected?.length, `${c.id}: 比較する本文がありません`);
      const a = actual[0]!,
        b = expected[0]!;
      const size = ((c.size / 100) * reference.width) / 960;
      const left = (c.x * reference.width) / 960 - 1;
      const top = Math.min(a.y, b.y) - size / 2;
      // 和文の字形の矩形は行送りより高い。次行の文字を記号・先頭文字の画素へ混ぜない。
      const aBottom = Math.min(a.y + a.height, actual[1]?.y ?? Infinity);
      const bBottom = Math.min(b.y + b.height, expected[1]?.y ?? Infinity);
      const bottom = Math.min(aBottom, bBottom);
      const markerA = ink(oursPng, { left, top, right: Math.floor(a.x), bottom });
      const markerB = ink(referencePng, { left, top, right: Math.floor(b.x), bottom });
      const bodyA = ink(oursPng, {
        left: Math.ceil(a.x),
        top: a.y,
        right: a.x + size * (c.text.startsWith("本文") ? 1 : 0.66),
        bottom: aBottom,
      });
      const bodyB = ink(referencePng, { left: Math.ceil(b.x), top: b.y, right: b.x + b.firstWidth, bottom: bBottom });
      const region = {
        left: Math.min(markerA.left, markerB.left) - 2,
        top: Math.min(markerA.top, markerB.top) - 2,
        right: Math.max(markerA.right, markerB.right) + 2,
        bottom: Math.max(markerA.bottom, markerB.bottom) + 2,
      };
      const markerImageA = glyph(oursPng, region, Math.floor(a.x)),
        markerImageB = glyph(referencePng, region, Math.floor(b.x));
      const pixels = comparePixels(markerImageA, markerImageB, 1);
      const unmatchedMarkerInk = unmatchedInk(markerImageA, markerImageB);
      const wrapsMatch =
        actual.length === expected.length && actual.every((line, i) => normalize(line.text) === normalize(expected[i]!.text));
      const linePositionsMatch = actual.length === expected.length && actual.every((line, i) => Math.abs(line.x - expected[i]!.x) <= 0.5);
      const markerDelta = difference(markerA, markerB),
        bodyDelta = difference(bodyA, bodyB);
      // 操作対象である記号・本文の開始位置を、字形の右端やAAの一致と区別する。
      // 輪郭の差も保存し、位置の一致を画素完全一致と扱わない。
      const markerPositionDelta = Math.max(Math.abs(markerA.left - markerB.left), Math.abs(markerA.top - markerB.top));
      const positionsMatch = wrapsMatch && linePositionsMatch && markerPositionDelta <= 1 && bodyDelta <= 1;
      const appearanceMatches = positionsMatch && markerDelta <= 1 && unmatchedMarkerInk === 0;
      results.push({
        id: c.id,
        positionsMatch,
        appearanceMatches,
        markerPositionDelta,
        wrapsMatch,
        linePositionsMatch,
        markerDelta,
        bodyDelta,
        unmatchedMarkerInk,
        markerPixelRatio: pixels.ratio,
        rawMarkerPixelRatio: pixels.rawRatio,
        ours: { marker: markerA, body: bodyA, lines: actual },
        reference: { marker: markerB, body: bodyB, lines: expected },
      });
      if (!appearanceMatches) writeFileSync(resolve(output, `${c.id}-marker-diff.png`), PNG.sync.write(pixels.diff));
    }
  }
  const report = {
    kind: "powerpoint-png-bullet-indent",
    positionsMatch: results.every((r) => r.positionsMatch),
    appearanceMatches: results.every((r) => r.appearanceMatches),
    pptxSha256: reference.pptxSha256,
    fonts,
    pngs,
    results,
  };
  writeFileSync(resolve(output, "report.json"), `${JSON.stringify(report, null, 2)}\n`);
  const pairs = reference.slides
    .map(
      (_, index) =>
        `<h2>スライド ${index + 1}</h2><div><img src="reference-${index + 1}.png" alt="PowerPoint"><img src="ours-${index + 1}.png" alt="cupptx"></div>`,
    )
    .join("");
  writeFileSync(
    resolve(output, "report.html"),
    `<!doctype html><meta charset="utf-8"><title>箇条書きのPNG比較</title><style>body{font:16px sans-serif}div{display:flex}img{width:50%;object-fit:contain}</style><p>開始位置・折り返し: ${results.filter((r) => r.positionsMatch).length}/${results.length}条件 / 輪郭比較: ${results.filter((r) => r.appearanceMatches).length}/${results.length}条件</p><p>左: PowerPointのPNG / 右: cupptx</p>${pairs}`,
  );
  console.log(
    JSON.stringify({
      positionsMatched: results.filter((r) => r.positionsMatch).length,
      appearancesMatched: results.filter((r) => r.appearanceMatches).length,
      total: results.length,
      output,
    }),
  );
  assert.ok(report.positionsMatch, "PowerPointのPNGと記号・本文位置・折り返しが一致しません。report.jsonを確認してください");
});

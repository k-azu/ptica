import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { PNG } from "pngjs";
import { getTextBody } from "../../packages/extension-office/src/model.ts";
import { checkArgs, measurementFonts, test } from "../playwright/fixtures.ts";
import { preparePage } from "./browser.ts";
import { caseSource, cases, deck, requiredFonts } from "./bullet-defaults-deck.ts";
import { assertRequiredFonts, fileFontMetrics, fontEnvironment, hash } from "./environment.ts";

interface NativeCase {
  id: string;
  page: number;
  level: number;
  marginLeft: number;
  indent: number;
  bullet: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
}
interface Rect {
  left: number;
  top: number;
  right: number;
  bottom: number;
}
function ink(png: PNG, region: Rect): Rect {
  const result = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
  for (let y = Math.max(0, Math.floor(region.top)); y < Math.min(png.height, Math.ceil(region.bottom)); y++)
    for (let x = Math.max(0, Math.floor(region.left)); x < Math.min(png.width, Math.ceil(region.right)); x++) {
      const i = (y * png.width + x) * 4;
      if (png.data[i]! + png.data[i + 1]! + png.data[i + 2]! >= 384) continue;
      result.left = Math.min(result.left, x);
      result.top = Math.min(result.top, y);
      result.right = Math.max(result.right, x + 1);
      result.bottom = Math.max(result.bottom, y + 1);
    }
  assert.ok(Object.values(result).every(Number.isFinite), "比較する記号または本文の画素がありません");
  return result;
}

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });
test("bullet-defaults-check", async ({ page }) => {
  test.setTimeout(180_000);
  const [referenceDirectory, output] = checkArgs();
  assert.ok(referenceDirectory && output, "PowerPointの標準UIによるPNG出力先と、比較結果の保存先を指定してください");
  const reference = JSON.parse(readFileSync(resolve(referenceDirectory, "positions.json"), "utf8").replace(/^\uFEFF/u, "")) as {
    kind: string;
    casesSha256: string;
    results: NativeCase[];
  };
  assert.equal(reference.kind, "powerpoint-ui-bullet-defaults");
  assert.equal(reference.casesSha256, hash(caseSource), "両アプリへ渡した操作入力が異なります");
  assert.equal(reference.results.length, cases.length);
  assert.equal(new Set(reference.results.map((r) => r.id)).size, cases.length);
  const fonts = fontEnvironment(deck, resolve("tests/visual/fonts.conf"), requiredFonts);
  assertRequiredFonts(fonts, requiredFonts);
  const metrics = fileFontMetrics(deck, resolve("tests/visual/fonts.conf"));
  await preparePage(page, 960);
  const layout = await page.evaluate(async ({ deck, metrics }) => window.cupptx.renderDeck(deck, {}, 960, metrics), { deck, metrics });
  // 段落の幅は、アプリ全体にborder-boxを指定した埋め込み先でも同じに保つ。
  await page.addStyleTag({ content: "*{box-sizing:border-box}" });
  const embedded = await page.evaluate(async ({ deck, metrics }) => window.cupptx.renderDeck(deck, {}, 960, metrics), { deck, metrics });
  assert.deepEqual(embedded, layout, "埋め込み先のCSSで本文位置や折り返しを変えない");
  const firstWidths = await page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>("[data-element-id]")].map((el) => {
      const run = el.querySelector(".cx-run:not([data-end])");
      const text = run && document.createTreeWalker(run, NodeFilter.SHOW_TEXT).nextNode();
      if (!text) throw new Error("本文がありません");
      const range = document.createRange();
      range.setStart(text, 0);
      range.setEnd(text, 1);
      return { id: el.dataset.elementId!, width: range.getBoundingClientRect().width };
    }),
  );
  mkdirSync(output, { recursive: true });
  const results = [];
  const pngs = [];
  for (const [index] of deck.slides.entries()) {
    const refBytes = readFileSync(resolve(referenceDirectory, `slide-${index + 1}.png`));
    const oursBytes = await page.locator(".cx-slide").nth(index).screenshot();
    writeFileSync(resolve(output, `reference-${index + 1}.png`), refBytes);
    writeFileSync(resolve(output, `ours-${index + 1}.png`), oursBytes);
    const native = PNG.sync.read(refBytes),
      ours = PNG.sync.read(oursBytes);
    assert.deepEqual([ours.width, ours.height, native.width, native.height], [960, 540, 960, 540]);
    pngs.push({ page: index + 1, nativeSha256: hash(refBytes), oursSha256: hash(oursBytes) });
    for (const expected of reference.results.filter((r) => r.page === index + 1)) {
      const c = cases.find((c) => c.id === expected.id);
      assert.ok(c, "比較対象がありません");
      const paragraph = getTextBody(deck, c.id).paragraphs[0]!;
      const line = layout[index]!.find((b) => b.elementId === c.id)?.paragraphs[0];
      assert.equal(line?.length, 1, "本文はPowerPointと同じ1行に収める");
      const actual = line[0]!;
      const y = 12 + (cases.indexOf(c) % 4) * 130;
      const firstWidth = firstWidths.find((r) => r.id === c.id)!.width;
      const bodyA = ink(ours, { left: Math.ceil(actual.x), top: y, right: actual.x + firstWidth, bottom: y + 120 });
      const bodyB = ink(native, { left: Math.ceil(expected.x), top: y, right: expected.x + expected.width, bottom: y + 120 });
      const markerA = expected.bullet ? ink(ours, { left: 23, top: y, right: Math.floor(actual.x), bottom: y + 120 }) : undefined;
      const markerB = expected.bullet ? ink(native, { left: 23, top: y, right: Math.floor(expected.x), bottom: y + 120 }) : undefined;
      const propertiesMatch =
        paragraph.marginLeft === expected.marginLeft &&
        paragraph.indent === expected.indent &&
        paragraph.level === expected.level &&
        (paragraph.bullet.kind !== "none") === expected.bullet;
      const positionsMatch =
        propertiesMatch &&
        Math.abs(actual.x - expected.x) <= 0.5 &&
        Math.abs(bodyA.left - bodyB.left) <= 1 &&
        (!markerA || Math.abs(markerA.left - markerB!.left) <= 1);
      results.push({
        id: c.id,
        propertiesMatch,
        positionsMatch,
        actual: {
          x: actual.x,
          body: bodyA,
          marker: markerA,
          marginLeft: paragraph.marginLeft,
          indent: paragraph.indent,
          level: paragraph.level,
        },
        expected: { ...expected, body: bodyB, marker: markerB },
      });
    }
  }
  writeFileSync(
    resolve(output, "report.json"),
    `${JSON.stringify({ casesSha256: reference.casesSha256, fonts, pngs, results }, null, 2)}\n`,
  );
  const pairs = deck.slides
    .map(
      (_, i) =>
        `<h2>スライド ${i + 1}</h2><div><img src="reference-${i + 1}.png" alt="PowerPoint"><img src="ours-${i + 1}.png" alt="cupptx"></div>`,
    )
    .join("");
  const matched = results.filter((r) => r.positionsMatch).length;
  writeFileSync(
    resolve(output, "report.html"),
    `<!doctype html><meta charset="utf-8"><title>箇条書きの初期位置</title><style>body{font:16px sans-serif}div{display:flex}img{width:50%;object-fit:contain}</style><p>同じ操作による設定値と開始位置: ${matched}/${cases.length}条件</p><p>左: PowerPointの標準UIで設定したPNG / 右: cupptx</p>${pairs}`,
  );
  console.log(JSON.stringify({ matched, total: cases.length }));
  assert.equal(matched, cases.length, "PowerPointの標準操作と記号・本文の開始位置が異なります。report.jsonを確認してください");
});

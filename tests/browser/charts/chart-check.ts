import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { loadDocument } from "@ptica/document";
import { isChartElement } from "@ptica/extension-chart";
import { strFromU8, unzipSync } from "fflate";
import { importPptx } from "../../fixtures/office-sdk.ts";
import { clickEditorButton, insertWithTool, pasteChartData } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1800, height: 1400 },
  launchOptions: measurementFonts,
});

test("chart-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  const click = (name: string) => clickEditorButton(page, name);
  await click("スライドを追加");
  const state = () =>
    page.evaluate(() => {
      const p = window.playground;
      return {
        deck: p.canvas.editor.deck,
        slide: p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!,
        index: p.canvas.state.slideIndex,
      };
    });
  for (const kind of ["棒", "折れ線", "円"]) {
    await insertWithTool(page, "グラフ", kind);
    assert.ok(await page.locator('.pg-canvas [data-extension="ptica.chart"] svg').count());
    // The data opens after the insertion with the focus on its first value, and each key changes the chart.
    for (const value of ["12", "18", "9"]) {
      await page.keyboard.type(value);
      await page.keyboard.press("Enter");
    }
    await page.keyboard.press("Escape");
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
    const changed = await state(),
      chart = changed.slide.elements.at(-1)!;
    assert.equal(chart.type, "custom");
    if (!isChartElement(chart)) throw new Error("グラフがありません");
    assert.deepEqual(chart.data.series[0]!.values, [12, 18, 9]);
    await click("元に戻す");
    assert.notDeepEqual((await state()).slide.elements.at(-1), chart);
    await click("やり直す");
    assert.deepEqual((await state()).slide.elements.at(-1), chart);
    if (kind !== "円") await click("スライドを追加");
  }
  const before = (await state()).deck;
  const saved = await page.evaluate(() => Array.from(window.playground.save()));
  assert.deepEqual(loadDocument(new Uint8Array(saved)).deck, before);
  const download = page.waitForEvent("download");
  await click("PowerPoint（.pptx）");
  const data = readFileSync((await (await download).path())!);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/charts-ui.pptx", data);
  const parts = unzipSync(data);
  assert.equal(Object.keys(parts).filter((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p)).length, 3);
  assert.ok(strFromU8(parts["ppt/charts/chart3.xml"]!).includes("<c:v>18</c:v>"));
  await page.screenshot({ path: "out/charts-ui.png" });
  console.log("グラフ3種の挿入・データ変更・Undo/Redo・保存・PPTX: 合格");
});

test("標準UIのグラフ挿入から負の値を含む棒グラフを出力する", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await clickEditorButton(page, "スライドを追加");
  await insertWithTool(page, "グラフ", "棒");
  await pasteChartData(page, "項目\t系列 A\nA\t10\nB\t-4.5");
  const svg = page.locator('.pg-canvas [data-type="custom"] svg');
  assert.equal(await svg.count(), 1);
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PowerPoint（.pptx）");
  const data = readFileSync((await (await download).path())!);
  const chart = importPptx(data)
    .deck.slides.flatMap((s) => s.elements)
    .filter(isChartElement)
    .at(-1);
  assert.ok(isChartElement(chart));
  assert.deepEqual(chart.data.series[0]!.values, [10, -4.5]);
});

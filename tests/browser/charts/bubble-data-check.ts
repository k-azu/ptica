import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import type { ChartElement } from "@ptica/extension-chart";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import { exportPptx, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { bubbleDeck } from "../../../packages/ooxml/examples/bubble-deck.ts";
import { revealEditorControl, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1100 } });
test("bubble-data-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const deck = bubbleDeck();
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["bubble"]));
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const before = await state();
  await setEditorProperty(page, "バブルの倍率(%)", "200");
  await setEditorProperty(page, "大きさの対応量", "w");
  await (await revealEditorControl(page, page.getByLabel("負の大きさのバブルを表示", { exact: true }))).check();
  await (await revealEditorControl(page, page.getByLabel("系列1を立体表示", { exact: true }))).check();
  await setEditorProperty(page, "系列1の負の値の塗り", "true");
  const input = await revealEditorControl(page, page.getByLabel("グラフのデータ(TSV)", { exact: true }));
  assert.ok((await input.inputValue()).startsWith("項目(XYZ)"));
  await input.fill("項目(XYZ)\t系列1 X\t系列1 Y\t系列1 大きさ\n0.7\t0.7\t2.7\t25\n1.8\t1.8\t3.2\t0\n2.6\t2.6\t0.8\t-9");
  await input.dispatchEvent("change");
  const changed = await state(),
    chart = (changed.slides[0]!.elements[0] as ChartElement).data;
  assert.equal(chart.kind, "bubble");
  assert.equal(chart.bubbleScale, 200);
  assert.equal(chart.bubbleSizeRepresents, "w");
  assert.equal(chart.showNegativeBubbles, true);
  assert.deepEqual(chart.series[0]!.bubbleSizes, [25, 0, -9]);
  assert.deepEqual(chart.series[0]!.values, [2.7, 3.2, 0.8]);
  assert.equal(chart.series[0]!.bubble3D, true);
  assert.equal(chart.series[0]!.bubbleInvertIfNegative, true);
  const output = exportPptx(changed),
    back = importPptx(output.data);
  assert.deepEqual((back.deck.slides[0]!.elements[0] as ChartElement).data, chart);
  assert.deepEqual(
    back.diagnostics.map((d) => d.code),
    ["approximated-bubble-rendering"],
  );
  assert.deepEqual(loadDocument(saveDocument(changed, {})).deck, changed);
  for (let i = 0; i < 6; i++) await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/bubble-native.pptx", output.data);
  assert.deepEqual(errors, []);
});

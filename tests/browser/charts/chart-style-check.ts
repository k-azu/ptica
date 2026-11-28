import assert from "node:assert/strict";
import { writeFileSync } from "node:fs";
import { type ChartElement, chartFromTsv, createChart } from "@ptica/extension-chart";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import { createEmptyDeck, createFrame, createSlide } from "../../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { revealEditorControl, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1500, height: 1100 } });
test("chart-style-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const deck = createEmptyDeck(),
    chart = chartFromTsv("項目\t売上\nA\t10\nB\t20", "bar");
  chart.style = { legacy: 18, modern: 118 };
  deck.slides.push(createSlide("s", [createChart("c", createFrame(500000, 500000, 6000000, 4000000), chart)]));
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["c"]));
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const data = async () => ((await state()).slides[0]!.elements[0] as ChartElement).data;
  const before = await state();
  await setEditorProperty(page, "スタイル番号 (1〜48)", "29");
  await setEditorProperty(page, "拡張番号 (101〜148)", "129");
  assert.deepEqual((await data()).style, { legacy: 29, modern: 129 });
  const details = page.locator('details[data-details="PowerPointのスタイル"]');
  assert.match((await details.textContent()) ?? "", /プレビューに反映されません/);
  await setEditorProperty(page, "グラフの形式", "line");
  assert.deepEqual((await data()).style, { legacy: 29, modern: 129 });
  const input = await revealEditorControl(page, page.getByLabel("グラフのデータ(TSV)", { exact: true }));
  await input.fill("項目\t売上\nA\t15\nB\t25");
  await input.dispatchEvent("change");
  assert.deepEqual((await data()).style, { legacy: 29, modern: 129 });
  const changed = await state();
  const check = async (label: string, value: boolean) =>
    (await revealEditorControl(page, page.getByLabel(label, { exact: true }))).setChecked(value);
  await check("拡張スタイルを使う", false);
  assert.deepEqual((await data()).style, { legacy: 29 });
  await check("スタイル番号を指定", false);
  assert.equal((await data()).style, undefined);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), changed);
  assert.deepEqual(loadDocument(saveDocument(changed, {})).deck, changed);
  const output = exportPptx(changed),
    back = importPptx(output.data);
  assert.deepEqual((back.deck.slides[0]!.elements[0] as ChartElement).data, (changed.slides[0]!.elements[0] as ChartElement).data);
  assert.deepEqual(
    back.diagnostics.map((d) => d.code),
    ["approximated-chart-style"],
  );
  for (let i = 0; i < 4; i++) await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  await check("スタイル番号を指定", false);
  await check("スタイル番号を指定", true);
  assert.deepEqual((await data()).style, { legacy: 2 });
  await check("拡張スタイルを使う", true);
  assert.deepEqual((await data()).style, { legacy: 2, modern: 102 });
  const invalid = await revealEditorControl(page, page.getByLabel("拡張番号 (101〜148)", { exact: true }));
  await invalid.fill("149");
  await invalid.dispatchEvent("change");
  assert.deepEqual((await data()).style, { legacy: 2, modern: 102 }, "範囲外の番号は文書に入れない");
  writeFileSync("out/chart-style-native.pptx", output.data);
  assert.deepEqual(errors, []);
});

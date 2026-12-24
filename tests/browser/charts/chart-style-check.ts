import assert from "node:assert/strict";
import { writeFileSync } from "node:fs";
import { type ChartElement, chartFromTsv, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";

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
  // The panel has no field for the style numbers of PowerPoint, since the slide does not show them. They stay in the
  // document through changes of the kind and of the data, and go back to PowerPoint.
  assert.equal(
    await page
      .locator(".pg-inspector")
      .getByLabel(/スタイル番号|拡張番号/)
      .count(),
    0,
  );
  await setEditorProperty(page, "グラフの種類", "line");
  assert.deepEqual((await data()).style, { legacy: 18, modern: 118 });
  const input = await revealEditorControl(page, page.getByLabel("グラフのデータ(TSV)", { exact: true }));
  await input.fill("項目\t売上\nA\t15\nB\t25");
  await input.dispatchEvent("change");
  const changed = await state();
  assert.deepEqual((await data()).style, { legacy: 18, modern: 118 });
  assert.deepEqual((await data()).series[0]!.values, [15, 25]);
  assert.deepEqual(loadDocument(officeSdk.saveDocument(changed, {})).deck, changed);
  const output = await exportPptx(changed),
    back = importPptx(output.data);
  assert.deepEqual((back.deck.slides[0]!.elements[0] as ChartElement).data, (changed.slides[0]!.elements[0] as ChartElement).data);
  assert.deepEqual(
    back.diagnostics.map((d) => d.code),
    ["unsupported-chart-style"],
  );
  for (let i = 0; i < 2; i++) await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  writeFileSync("out/chart-style-native.pptx", output.data);
  assert.deepEqual(errors, []);
});

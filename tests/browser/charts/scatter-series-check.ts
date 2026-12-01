import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { type ChartElement, createChart } from "@ptica/extension-chart";
import { loadDocument, saveDocument } from "../../../packages/extension-office/src/document.ts";
import { createEmptyDeck, createFrame, createSlide } from "../../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../../packages/extension-office/src/pptx.ts";
import { revealEditorControl } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1100 } });
test("scatter-series-check", async ({ page }) => {
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(serverURL("playground"));
  await page.waitForFunction(() => !!window.playground);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 8000000, 5000000), {
        kind: "scatter",
        title: "",
        categories: ["1", "2"],
        xValues: [1, 2],
        scatterLines: true,
        legend: "none",
        series: [
          { name: "甲", values: [10, 10], color: { kind: "rgb", value: "FF0000" } },
          { name: "乙", values: [10, 10], xValues: [9, 8], color: { kind: "rgb", value: "0000FF" } },
        ],
      }),
    ]),
  );
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  await page.evaluate(() => window.playground.canvas.select(["c"]));
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const input = await revealEditorControl(page, page.getByLabel("グラフのデータ(TSV)", { exact: true }));
  assert.equal(await input.inputValue(), "項目(XY)\t甲 X\t甲 Y\t乙 X\t乙 Y\n1\t1\t10\t9\t10\n2\t2\t10\t8\t10");
  const before = await state();
  await input.fill("項目(XY)\t甲 X\t甲 Y\t乙 X\t乙 Y\n1\t1\t10\t-3.5\t10\n2\t2\t10\t8\t10");
  await input.dispatchEvent("change");
  const changed = await state(),
    chart = (changed.slides[0]!.elements[0] as ChartElement).data;
  assert.deepEqual(chart.xValues, [1, 2]);
  assert.deepEqual(chart.series[1]!.xValues, [-3.5, 8]);
  assert.deepEqual(
    chart.series.map((s) => s.values),
    [
      [10, 10],
      [10, 10],
    ],
  );
  assert.deepEqual(loadDocument(saveDocument(changed, {})).deck, changed);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  const output = exportPptx(changed),
    back = importPptx(output.data);
  assert.deepEqual((back.deck.slides[0]!.elements[0] as ChartElement).data, chart);
  assert.deepEqual(back.diagnostics, []);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/scatter-series.pptx", output.data);
  assert.deepEqual(errors, []);
});

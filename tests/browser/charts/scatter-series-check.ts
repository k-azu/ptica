import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { type ChartElement, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../fixtures/office-sdk.ts";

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
  const before = await state();
  await page.locator('.pg-bubble [aria-label="データを編集"]').click();
  const rows = await page
    .getByRole("row")
    .evaluateAll((rows) => rows.map((row) => [...row.children].map((cell) => cell.querySelector("input")?.value ?? cell.textContent)));
  // Each series has X values of its own.
  assert.deepEqual(rows.slice(0, 3), [
    ["X", "甲", "X", "乙", ""],
    ["1", "10", "9", "10", ""],
    ["2", "10", "8", "10", ""],
  ]);
  await page.getByRole("gridcell", { name: "9", exact: true }).click();
  await page.keyboard.type("-3.5");
  await page.keyboard.press("Escape");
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
  assert.deepEqual(loadDocument(officeSdk.saveDocument(changed, {})).deck, changed);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  assert.deepEqual(await state(), before);
  const output = await exportPptx(changed),
    back = importPptx(output.data);
  assert.deepEqual((back.deck.slides[0]!.elements[0] as ChartElement).data, chart);
  assert.deepEqual(back.diagnostics, []);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/scatter-series.pptx", output.data);
  assert.deepEqual(errors, []);
});

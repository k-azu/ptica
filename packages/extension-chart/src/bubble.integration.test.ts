import { type ChartElement, chartExtension, chartFromTsv, createChart } from "@ptica/extension-chart";
import { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide, Editor, moveBy } from "@ptica/extension-office/model";
import { expect, it } from "vitest";

it("バブルのデータと設定を変える操作を移動と混ぜてUndo/Redoする", () => {
  const deck = createEmptyDeck(),
    data = chartFromTsv("項目(XYZ)\t甲 X\t甲 Y\t甲 大きさ\n1\t1\t10\t4", "bubble");
  deck.slides.push(createSlide("s", [createChart("c", createFrame(0, 0, 5000000, 3000000), data)]));
  const editor = new Editor(deck, { extensions: chartExtension.model }),
    before = editor.deck;
  let seed = 123;
  for (let i = 0; i < 30; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const chart = structuredClone((editor.deck.slides[0]!.elements[0] as ChartElement).data);
    chart.series[0]!.bubbleSizes![0] = (seed % 100) - 50;
    chart.bubbleScale = seed % 301;
    chart.showNegativeBubbles = seed % 2 === 0;
    const operations =
      i % 3 === 0 ? moveBy(editor.deck, ["c"], 100, -100) : [{ type: "setCustomData", elementId: "c", dataVersion: 1, data: chart }];
    expect(editor.transact({ operations }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

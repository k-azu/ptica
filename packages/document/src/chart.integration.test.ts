import { createEmptyDeck, createFrame, createSlide } from "@ptica/core";
import { Editor } from "@ptica/core/app-api";
import { chartExtension, createChart } from "@ptica/extension-chart";
import { expect, it } from "vitest";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { loadDocument, saveDocument } from "./index.ts";

it("保存済みの拡張形式の複合グラフを開き、系列を書き換えて再保存しても書式・第2軸を保持する", () => {
  const chart = {
    kind: "bar" as const,
    title: "件数",
    categories: ["甲", "乙"],
    series: [
      { name: "実績", values: [2, 7], color: { kind: "theme" as const, value: "accent1" as const } },
      { name: "目標", values: [3, 6], kind: "line" as const, secondaryAxis: true, color: { kind: "rgb" as const, value: "AB0099" } },
    ],
    secondaryValueAxis: { title: "比率", numberFormat: "0.0%" },
  };
  const el = { ...createChart("chart", createFrame(0, 0, 2000000, 1000000), chart), name: "実績と目標" };
  const deck = { ...createEmptyDeck(), slides: [createSlide("s", [el])] };
  const bytes = saveDocument(deck, {});
  const editor = new Editor(loadDocument(bytes).deck, { extensions: chartExtension.model });
  const changed = { ...chart, series: chart.series.map((s, i) => (i === 0 ? { ...s, values: [4, 7] } : s)) };
  expect(editor.transact({ operations: [{ type: "setCustomData", elementId: "chart", dataVersion: 1, data: changed }] }).ok).toBe(true);
  expect(loadDocument(saveDocument(officeSdk.storeDocument(editor.deck), {})).deck.slides[0]!.elements[0]).toEqual({
    ...el,
    data: changed,
  });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(deck);
});

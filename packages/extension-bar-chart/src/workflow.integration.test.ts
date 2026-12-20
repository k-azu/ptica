import { officeExtension } from "@ptica/extension-office";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { BAR_CHART_ID, barChartExtension } from "./index.ts";

const frame = createFrame(500000, 700000, 4000000, 2800000);
const input = {
  title: "件数",
  seriesName: "合計",
  points: [
    { label: "A", value: 2 },
    { label: "B", value: 5 },
  ],
};
function fixture() {
  const extensions = barChartExtension.model;
  const el = extensions.createElement(BAR_CHART_ID, "sales", input, frame);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [el]));
  return { extensions, editor: new Editor(deck, { extensions }) };
}
it("登録した棒グラフの系列と位置を編集し、Undo/Redo・保存・PPTXのブックまで通す", async () => {
  const { extensions, editor } = fixture();
  const initial = editor.deck;
  const moved = { ...frame, x: frame.x + 127000 };
  const setValues = extensions.command("barChart.setValues", editor.deck, { elementId: "sales", values: [2, 8] });
  expect(editor.transact({ operations: [...setValues, { type: "setElementProps", elementId: "sales", props: { frame: moved } }] }).ok).toBe(
    true,
  );
  const revised = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(initial);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(revised);
  const saved = loadDocument(officeSdk.saveDocument(revised, {})).deck;
  const sdk = createSlideSdk(officeExtension, barChartExtension);
  const { data } = await sdk.exportPptx(sdk.storeDocument(saved));
  expect(data).toEqual((await sdk.exportPptx(sdk.storeDocument(saved))).data);
  expect(importPptx(data).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    name: "件数",
    frame: moved,
    data: { kind: "bar", categories: ["A", "B"], series: [{ name: "合計", values: [2, 8] }] },
  });
  const book = Object.entries(unzipSync(data)).find(([key]) => key.endsWith(".xlsx"))![1];
  expect(strFromU8(unzipSync(book)["xl/worksheets/sheet1.xml"]!)).toContain('<c r="B3"><v>8</v></c>');
  expect(() => extensions.command("barChart.setValues", saved, { elementId: "sales", values: [9] })).toThrow(
    expect.objectContaining({ code: "extension-input" }),
  );
  expect(() => extensions.command("barChart.setValues", saved, { elementId: "unknown", values: [2, 5] })).toThrow(
    expect.objectContaining({ code: "not-found" }),
  );
});

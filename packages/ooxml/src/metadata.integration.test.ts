import { createEmptyDeck, createFrame, createGroup, createSlide, createTable } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { exportPptx } from "../../../tests/fixtures/office-sdk.ts";

it("出力しないメタデータの場所を診断し、PPTXの描画内容と決定性を保つ", async () => {
  const deck = createEmptyDeck();
  const table = createTable("t", createFrame(0, 0, 2000000, 1000000), 1, 1);
  const group = createGroup("g", [table]);
  const slide = createSlide("s", [group]);
  deck.slides.push(slide);
  deck.sections = [{ id: "sec", name: "章", slideIds: ["s"] }];
  const before = await exportPptx(deck);
  for (const item of [deck, slide, deck.sections[0]!, group, table, ...table.rows, ...table.columns, ...table.cells])
    item.metadata = { app: { recordId: "external" } };
  const after = await exportPptx(deck);
  expect(after.data).toEqual(before.data);
  expect((await exportPptx(deck)).data).toEqual(after.data);
  expect(after.diagnostics.filter((d) => d.code === "metadata-not-exported").map((d) => d.path)).toEqual([
    ["metadata"],
    ["sections", 0, "metadata"],
    ["slides", 0, "metadata"],
    ["slides", 0, "elements", 0, "metadata"],
    ["slides", 0, "elements", 0, "children", 0, "metadata"],
    ...["rows", "columns", "cells"].map((key) => ["slides", 0, "elements", 0, "children", 0, key, 0, "metadata"]),
  ]);
});

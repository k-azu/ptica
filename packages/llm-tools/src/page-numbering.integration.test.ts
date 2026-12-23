import { createEmptyDeck, createSlide, Editor, pageNumberElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

it("numbers the pages with the example of the schema, reads the numbers back, and one undo removes them", () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("cover"), createSlide("body")];
  const e = new Editor(deck),
    tools = createDeckTools(e);
  const help = toolValue(tools.execute("get_edit_schema", { type: "setPageNumbering" }));
  expect(help.example).toMatchObject({ enabled: true, start: 0, hideFirst: true });
  const result = tools.execute("edit_deck", {
    baseVersion: 0,
    title: "番号",
    edits: [help.example, { type: "addSlide", id: "end" }],
  });
  expect(result.isError, result.content).toBe(false);
  const preview = toolValue(tools.execute("read_deck", { includeElements: true }));
  expect(preview.pageNumbering).toEqual({ enabled: true, start: 0 });
  expect(preview.slides[0].elements[0].pageNumber).toEqual({ visible: false });
  expect(preview.slides[2].elements[0].text).toBe("2");
  expect(pageNumberElement(e.deck.slides[1]!)!.pageNumber!.visible).toBe(true);
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(deck);
});

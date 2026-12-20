import { createEmptyDeck, createSlide, Editor, pageNumberElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

it("スキーマと例から番号を提案でき、未承認の設定・番号を読み、承認とUndoできる", () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("cover"), createSlide("body")];
  const e = new Editor(deck),
    tools = createDeckTools(e);
  const help = toolValue(tools.execute("get_edit_schema", { type: "setPageNumbering" }));
  expect(help.example).toMatchObject({ enabled: true, start: 0, hideFirst: true });
  const proposal = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "番号",
    edits: [help.example, { type: "addSlide", id: "end" }],
  });
  expect(proposal.isError, proposal.content).toBe(false);
  const proposalId = toolValue(proposal).proposalId;
  const preview = toolValue(tools.execute("read_deck", { proposalId, includeElements: true }));
  expect(preview.pageNumbering).toEqual({ enabled: true, start: 0 });
  expect(preview.slides[0].elements[0].pageNumber).toEqual({ visible: false });
  expect(preview.slides[2].elements[0].text).toBe("2");
  expect(e.deck).toEqual(deck);
  expect(tools.accept(proposalId).ok).toBe(true);
  expect(pageNumberElement(e.deck.slides[1]!)!.pageNumber!.visible).toBe(true);
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(deck);
});

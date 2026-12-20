import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  Editor,
  inspectSlide,
  type TextBody,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, withEditSuggestions } from "./index.ts";

// 段落1つにつき高さ 300000 EMU を要する計測。
const measure = (_deck: unknown, body: TextBody, width: number) => ({ width, height: body.paragraphs.length * 300000 });
function setup() {
  const deck = createEmptyDeck();
  const text = (lines: number, anchor: "top" | "middle" = "top") =>
    createTextBody(
      Array.from({ length: lines }, (_, i) => createParagraph([createTextRun(`行${i}`)])),
      { anchor },
    );
  deck.slides.push(
    createSlide("s", [
      createShape("over", "rect", createFrame(100000, 100000, 2000000, 400000), { text: text(2) }),
      createShape("centered", "rect", createFrame(100000, 1000000, 2000000, 300000), { text: text(2, "middle") }),
      createShape("roomy", "rect", createFrame(100000, 2000000, 2000000, 900000), { text: text(1) }),
    ]),
  );
  const editor = new Editor(deck);
  return { editor, tools: createDeckTools(editor, { measureText: measure }) };
}

it("fitTextは収まらない枠だけを必要な高さまで広げ、縦揃えの基準点と自動調整の設定を保つ", () => {
  const { editor, tools } = setup();
  const result = tools.execute("propose_edits", { baseVersion: 0, label: "収める", edits: [{ type: "fitText", slideId: "s" }] });
  expect(result.isError, result.content).toBe(false);
  expect(tools.accept(toolValue(result).proposalId).ok).toBe(true);
  const [over, centered, roomy] = editor.deck.slides[0]!.elements as Extract<
    (typeof editor.deck.slides)[0]["elements"][number],
    { type: "shape" }
  >[];
  expect(over!.frame).toMatchObject({ y: 100000, cy: 600000 });
  expect(over!.text!.autofit.kind).toBe("none");
  // 中央揃えは中心を保って上下に広げる。
  expect(centered!.frame).toMatchObject({ y: 850000, cy: 600000 });
  // 余裕のある枠は縮めない。
  expect(roomy!.frame.cy).toBe(900000);
  expect(inspectSlide(editor.deck, "s", (body, width) => measure(null, body, width)).issues).toEqual([]);
});

it("検査結果のresize-textにfitTextの編集を付け、そのまま提案できる", () => {
  const { editor, tools } = setup();
  const report = inspectSlide(editor.deck, "s", (body, width) => measure(null, body, width));
  const issues = withEditSuggestions(editor.deck, "s", report.issues);
  const edit = issues[0]!.suggestions.find((s) => s.edit)?.edit;
  expect(edit).toEqual({ type: "fitText", slideId: "s", elementIds: ["over"] });
  const result = tools.execute("propose_edits", { baseVersion: 0, label: "収める", edits: [edit] });
  expect(result.isError, result.content).toBe(false);
  expect(toolValue(result).changes.elements).toEqual(["over"]);
});

it("計測できないホストと、直下でない要素の指定はエラーにする", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  editor.transact({ operations: [{ type: "insertSlide", index: 0, slide: createSlide("s") }] });
  tools.execute("read_deck", {});
  const result = tools.execute("propose_edits", { baseVersion: 1, label: "収める", edits: [{ type: "fitText", slideId: "s" }] });
  expect(result.isError).toBe(true);
  expect(result.content).toContain("measurement");
  const { tools: measured } = setup();
  expect(
    measured.execute("propose_edits", { baseVersion: 0, label: "x", edits: [{ type: "fitText", slideId: "s", elementIds: ["none"] }] })
      .isError,
  ).toBe(true);
});

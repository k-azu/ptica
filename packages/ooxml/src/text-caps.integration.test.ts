import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type ShapeElement,
  setTextStyle,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";

it.each(["none", "all", "small"] as const)("文字列を変更せず原本の大文字指定%sを保持し、編集・Undo・再出力できる", async (caps) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("t", createFrame(0, 0, 2000000, 1000000), createTextBody([createParagraph([createTextRun("Abc Straße 日本語")])])),
    ]),
  );
  const parts = (await exportPptxParts(deck)).data;
  parts.set("ppt/slides/slide1.xml", String(parts.get("ppt/slides/slide1.xml")).replace(/<a:rPr\b/, `<a:rPr cap="${caps}"`));
  const original = importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
  expect(original.diagnostics).toEqual([]);
  const shape = original.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape.text!.paragraphs[0]!.inlines[0]).toMatchObject({ text: "Abc Straße 日本語", style: { caps } });
  const editor = new Editor(original.deck),
    before = editor.deck;
  expect(
    editor.transact({
      operations: setTextStyle(editor.deck, { elementId: shape.id, from: 0, to: 3 }, { caps: caps === "all" ? "small" : "all" }),
    }).ok,
  ).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  const exported = await exportPptx(editor.deck);
  expect(exported.data).toEqual((await exportPptx(editor.deck)).data);
  expect((importPptx(exported.data).deck.slides[0]!.elements[0] as ShapeElement).text).toEqual(shape.text);
});

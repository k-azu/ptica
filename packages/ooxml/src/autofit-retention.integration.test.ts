import { autoFitTextBox, resolvedTextBody } from "@ptica/core/engine";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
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
  setPlainText,
} from "@ptica/extension-office/model";
import { exportPptx, exportPptxParts, importPptx } from "@ptica/extension-office/pptx";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";

function fixture(autofit: string) {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 2000000, 1000000),
        createTextBody([createParagraph([createTextRun("本文")], { lineSpacing: { kind: "percent", value: 150000 } })]),
      ),
    ]),
  );
  const parts = exportPptxParts(deck).data;
  parts.set("ppt/slides/slide1.xml", String(parts.get("ppt/slides/slide1.xml")).replace("</a:bodyPr>", `${autofit}</a:bodyPr>`));
  return importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
}
it("原本の文字サイズ・行間と自動縮小の値を分けて保持し、再出力で二重に縮小しない", () => {
  const result = fixture('<a:normAutofit fontScale="75000" lnSpcReduction="20000"/>');
  expect(result.diagnostics).toEqual([]);
  const shape = result.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape.text).toMatchObject({
    autofit: { kind: "shrinkText", fontScale: 75000, lineSpacingReduction: 20000 },
    paragraphs: [{ lineSpacing: { kind: "percent", value: 150000 }, inlines: [{ style: { size: 1800 } }] }],
  });
  expect(resolvedTextBody(shape.text!)).toMatchObject({
    paragraphs: [{ lineSpacing: { kind: "percent", value: 130000 }, inlines: [{ style: { size: 1400 } }] }],
  });
  expect(loadDocument(saveDocument(result.deck, {})).deck).toEqual(result.deck);
  const exported = exportPptx(result.deck);
  expect(exported.data).toEqual(exportPptx(result.deck).data);
  expect((importPptx(exported.data).deck.slides[0]!.elements[0] as ShapeElement).text).toEqual(shape.text);
});
it("原本の図形自動調整は本文編集に追従し、枠と本文を同時にUndoする", () => {
  const result = fixture("<a:spAutoFit/>");
  expect(result.diagnostics).toEqual([]);
  const shape = result.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape.text!.autofit).toEqual({ kind: "resizeShape" });
  const editor = new Editor(result.deck, {
    deriveOperations: (next) =>
      autoFitTextBox(next, shape.id, (body) => ({
        width: 1000000,
        height: body.paragraphs[0]!.inlines.reduce((sum, i) => sum + (i.type === "text" ? i.text.length : 0), 0) * 300000,
      })),
  });
  const before = editor.deck;
  expect(editor.transact({ operations: setPlainText(editor.deck, shape.id, "長い本文に書き換える") }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]!.frame.cy).toBeGreaterThan(shape.frame.cy);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});

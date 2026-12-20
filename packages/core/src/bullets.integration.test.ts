import {
  bulletNumbers,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  elementAssetIds,
  getTextBody,
  importMasters,
  pasteElements,
  points,
  replaceTextRange,
  setParagraphStyle,
  validateDeck,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const para = (startAt = 3, level = 0, restart?: boolean) =>
  createParagraph([createTextRun("本文")], {
    level,
    bullet: { kind: "number", scheme: "arabicPeriod", startAt, ...(restart !== undefined ? { restart } : {}) },
  });

it("複数段落の開始番号は先頭だけで振り直し、Enter後は続ける。Undo/Redoで戻せる", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, points(300), points(200)), createTextBody([para(), para()]))]));
  const editor = new Editor(deck),
    before = editor.deck;
  expect(
    editor.transact({
      operations: setParagraphStyle(
        editor.deck,
        { elementId: "t" },
        { bullet: { kind: "number", scheme: "alphaUcPeriod", startAt: 4, restart: true } },
      ),
    }).ok,
  ).toBe(true);
  expect(editor.transact({ operations: replaceTextRange(editor.deck, { elementId: "t" }, 2, 2, "\n") }).ok).toBe(true);
  expect(bulletNumbers(getTextBody(editor.deck, "t").paragraphs)).toEqual(["D.", "E.", "F."]);
  const after = editor.deck;
  editor.undo();
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  editor.redo();
  expect(editor.deck).toEqual(after);
});
it("画像箇条書きの参照を検証し、別文書・マスターの取り込みでも画像を複製する", () => {
  const source = createEmptyDeck();
  const box = createTextBox(
    "t",
    createFrame(0, 0, points(200), points(100)),
    createTextBody([createParagraph([], { bullet: { kind: "image", assetId: "photo", size: 75000 } })]),
  );
  source.slides.push(createSlide("s", [box]));
  expect(validateDeck(source).some((e) => e.code === "missing-asset")).toBe(true);
  source.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 20, pixelHeight: 10 });
  expect(validateDeck(source)).toEqual([]);
  const target = createEmptyDeck();
  target.slides.push(createSlide("target"));
  const result = pasteElements(target, "target", source, ["t"]);
  const editor = new Editor(target);
  expect(editor.transact({ operations: result.operations }).ok).toBe(true);
  expect(Object.values(result.assetIds)).toEqual(["photo"]);
  expect(elementAssetIds(editor.deck.slides[0]!.elements[0]!)).toEqual(Object.keys(result.assetIds));
  source.masters = [{ id: "master", name: "原本", background: { kind: "none" }, elements: [{ ...box, id: "master-box" }] }];
  const masters = importMasters(editor.deck, source, ["master"]);
  expect(editor.transact({ operations: masters.operations }).ok).toBe(true);
  expect(elementAssetIds(editor.deck.masters![0]!.elements[0]!)).toEqual(Object.keys(masters.assetIds));
});

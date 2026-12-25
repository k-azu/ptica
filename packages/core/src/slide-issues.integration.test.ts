// 検査結果の直す操作を Editor に渡し、検証を通って問題が消えることを確かめる。

import {
  createDeck,
  createEmptyDeck,
  createFrame,
  createImage,
  createShape,
  createSlide,
  describeSlideIssues,
  Editor,
  scanSlideIssues,
  setPlainText,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

it("画像の縦横比の崩れを文字のはみ出しと分けて示し、縦横比を戻す操作を付ける", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "a", kind: "image", uri: "asset:a", mimeType: "image/png", pixelWidth: 400, pixelHeight: 300 });
  deck.slides.push(createSlide("s", [createImage("img", "a", createFrame(0, 0, 800000, 300000))]));
  const [issue] = describeSlideIssues(deck, "s");
  expect(scanSlideIssues(deck, "s").next().value).toMatchObject([{ key: issue!.key }]);
  expect(issue).toMatchObject({ elementId: "img", severity: "warning", message: "Picture img: image aspect ratio is distorted" });
  const editor = new Editor(deck);
  expect(editor.transact({ operations: issue!.fixes[0]!.operations(editor.deck), origin: "user" }).ok).toBe(true);
  expect(describeSlideIssues(editor.deck, "s")).toEqual([]);
});

it("checks what is on a layout like what is on a slide, and corrects it there", () => {
  const editor = new Editor(createDeck());
  const [layout] = editor.deck.masterLayouts!;
  const { cx, cy } = editor.deck.slideSize;
  const element = createShape("mark", "rect", createFrame(cx - 100, cy - 100, 200, 200));
  editor.transact({ operations: [{ type: "insertElement", slideId: layout!.id, parentId: null, index: 9, element }] });
  const [title] = editor.deck.masterLayouts![0]!.elements;
  editor.transact({ operations: setPlainText(editor.deck, { elementId: title!.id }, "題名を入力") });
  const measure = () => ({ width: title!.frame.cx, height: title!.frame.cy * 2 });
  const issues = describeSlideIssues(editor.deck, layout!.id, { elementIds: ["mark"] });
  expect(issues.map(({ issue, elementId }) => [issue.code, elementId])).toEqual([["outside-slide", "mark"]]);
  const overflow = describeSlideIssues(editor.deck, layout!.id, { measure, elementIds: [title!.id] })[0]!;
  const operations = [issues[0]!, overflow].flatMap(({ fixes }) => fixes[0]!.operations(editor.deck));
  expect(editor.transact({ operations, origin: "user" }).ok).toBe(true);
  const { elements } = editor.deck.masterLayouts![0]!;
  expect(elements.at(-1)!.frame).toMatchObject({ x: cx - 200, y: cy - 200 });
  expect(elements[0]!.frame.cy).toBeGreaterThan(title!.frame.cy);
});

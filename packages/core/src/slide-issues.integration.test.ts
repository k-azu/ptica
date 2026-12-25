// 検査結果の直す操作を Editor に渡し、検証を通って問題が消えることを確かめる。

import { createEmptyDeck, createFrame, createImage, createSlide, describeSlideIssues, Editor, scanSlideIssues } from "@ptica/core";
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

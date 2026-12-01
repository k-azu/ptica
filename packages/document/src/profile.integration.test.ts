import { createEmptyDeck, createFrame, createShape, createSlide, Editor } from "@ptica/core";
import { loadDocument, saveDocument } from "@ptica/document";
import { saveDocument as saveOffice } from "@ptica/extension-office/document";
import * as office from "@ptica/extension-office/model";
import { expect, it } from "vitest";

it("基本SDKで編集した文書を同じバイト列へ保存でき、Office固有の形状も代替図形と拡張データで開ける", () => {
  const deck = createEmptyDeck(),
    frame = createFrame(0, 0, 1000, 1000);
  deck.slides.push(createSlide("s", [createShape("a", "ellipse", frame)]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "図形" } }] }).ok).toBe(true);
  const saved = saveDocument(editor.deck, {});
  expect(saveDocument(loadDocument(saved).deck, {})).toEqual(saved);
  const star = { ...deck, slides: [office.createSlide("s", [office.createShape("star", "star5", frame)])] };
  expect(loadDocument(saveOffice(star, {})).deck.slides[0]?.elements[0]).toMatchObject({
    geometry: "rect",
    geometryExtension: { extension: "cupptx.office.geometry", data: { geometry: "star5" } },
  });
});

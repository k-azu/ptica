import { createEmptyDeck, createFrame, createImage, createSlide, createTemplateSet } from "@ptica/core";
import { strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { loadDocument, loadTemplateSet, saveDocument, saveTemplateSet } from "./index.ts";

function sample() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("cover"), createSlide("body", [createImage("pic", "image", createFrame(0, 0, 100, 100))]));
  const template = createTemplateSet(deck, "ブランド", [
    { slideId: "cover", name: "表紙" },
    { slideId: "body", name: "画像" },
  ]);
  return {
    template: { ...template, deck: officeSdk.storeDocument(template.deck) },
    images: { image: new Uint8Array([137, 80, 78, 71]) },
  };
}
it("名前・テーマ・複数レイアウト・画像を決定的に保存し、通常の文書としても開ける", () => {
  const data = sample(),
    bytes = saveTemplateSet(data.template, data.images);
  expect(loadTemplateSet(bytes)).toEqual(data);
  expect(saveTemplateSet(data.template, data.images)).toEqual(bytes);
  expect(loadDocument(bytes)).toEqual({ deck: data.template.deck, images: data.images });
});
it("メタ情報・画像の欠落、不正な版、サイズ上限で拒否する", () => {
  const data = sample(),
    bytes = saveTemplateSet(data.template, data.images);
  expect(() => loadTemplateSet(saveDocument(data.template.deck, data.images))).toThrow("Missing template set information");
  expect(() => saveTemplateSet(data.template, {})).toThrow("image data");
  expect(() => loadTemplateSet(bytes, 10)).toThrow("limit");
  for (const patch of [{ version: data.template.version + 1 }, { layouts: [{ slideId: "missing", name: "表紙" }] }, { deck: {} }]) {
    const parts = unzipSync(bytes);
    const { deck: _, ...metadata } = data.template;
    parts["template-set.json"] = strToU8(JSON.stringify({ ...metadata, ...patch }));
    expect(() => loadTemplateSet(zipSync(parts))).toThrow(expect.objectContaining({ code: "invalid-template-set" }));
  }
  const parts = unzipSync(bytes);
  delete parts["assets/image"];
  expect(() => loadTemplateSet(zipSync(parts))).toThrow("image data");
});

it("counts the template set information as a file when saving", () => {
  const data = sample();
  // document.json, template-set.json and 9,999 images make one entry more than reading allows.
  for (let i = 1; i < 9999; i++) {
    const id = `extra${i}`;
    data.template.deck.assets.push({ id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    (data.images as Record<string, Uint8Array>)[id] = data.images.image;
  }
  expect(() => saveTemplateSet(data.template, data.images)).toThrow("10001 files");
  data.template.deck.assets.pop();
  expect(loadTemplateSet(saveTemplateSet(data.template, data.images)).template.deck.assets).toHaveLength(9998);
});

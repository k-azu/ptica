import { expect, it } from "vitest";
import { projectTextChange } from "./project.ts";

it.each([
  ["", "追加"],
  ["削除", ""],
  ["同じ", "同じ"],
  ["a😀b", "a😁b"],
  ["abc", "xabc"],
  ["abc", "abc末尾"],
  ['{"x":100,"text":"日本語"}', '{"x":200,"text":"日本語"}'],
])("差分だけでJSONの変更を復元できる: %s", (before, after) => {
  const change = projectTextChange(before, after);
  expect(change ? before.slice(0, change.offset) + change.text + before.slice(change.offset + change.length) : before).toBe(after);
  if (before === "a😀b") expect(change).toEqual({ offset: 1, length: 2, text: "😁" });
});
it("大きい本文を保った移動では座標の差だけを返す", () => {
  const suffix = ',"text":"' + "本文".repeat(10000) + '"}';
  expect(projectTextChange('{"x":100' + suffix, '{"x":200' + suffix)).toEqual({ offset: 5, length: 1, text: "2" });
});

it("共有画像参照を保存・復元し、外部パスを拒否する", async () => {
  const { createEmptyDeck } = await import("@ptica/extension-office/model");
  const { encodeProject, decodeProject, projectImages } = await import("./project.ts");
  const deck = createEmptyDeck();
  const files = { sameId: `assets/${"a".repeat(64)}.bin` };
  const text = encodeProject(deck, files);
  expect(projectImages(text)).toEqual(files);
  expect(decodeProject(text)).toEqual(deck);
  expect(projectImages(encodeProject(deck))).toEqual({});
  expect(projectImages(encodeProject(deck))["constructor"]).toBeUndefined();
  expect(projectImages(encodeProject(deck, { constructor: files.sameId }))["constructor"]).toBe(files.sameId);
  for (const path of ["../outside.bin", "file:///outside", "assets/../../outside.bin"])
    expect(() => projectImages(JSON.stringify({ images: { x: path } }))).toThrow();
});

it("JSONとアーカイブが星形を同じ正本で保存し、基本ホストの移動を復元する", async () => {
  const office = await import("@ptica/extension-office/model");
  const archive = await import("@ptica/extension-office/document");
  const core = await import("@ptica/core");
  const { loadDocument } = await import("@ptica/document");
  const { encodeProject, decodeProject } = await import("./project.ts");
  const deck = office.createEmptyDeck();
  deck.slides.push(office.createSlide("s", [office.createShape("a", "star5", office.createFrame(0, 0, 500000, 500000))]));
  const json = JSON.parse(encodeProject(deck));
  expect(json.deck).toEqual(loadDocument(archive.saveDocument(deck, {})).deck);
  const editor = new core.Editor(json.deck);
  expect(editor.transact({ operations: core.moveBy(editor.deck, ["a"], 100, 200) }).ok).toBe(true);
  expect(decodeProject(encodeProject(editor.deck)).slides[0]!.elements[0]).toMatchObject({ geometry: "star5", frame: { x: 100, y: 200 } });
});

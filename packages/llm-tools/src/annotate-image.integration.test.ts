// 画像の範囲を囲み、説明文へつなぐ編集が、一つの提案で作れ、画像の移動に囲みと線が追従することを確かめる。

import { lineEndpoints } from "@ptica/extension-office/app-api";
import { createEmptyDeck, Editor, type ImageElement, inspectSlide, points, type ShapeElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

function setup() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "shot", kind: "image", uri: "asset:shot", mimeType: "image/png", pixelWidth: 1000, pixelHeight: 500 });
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const run = (edits: unknown[]) => {
    const result = toolValue(tools.execute("propose_edits", { baseVersion: editor.version, label: "注釈", edits }));
    if (result.error) throw new Error(JSON.stringify(result));
    expect(tools.accept(result.proposalId).ok).toBe(true);
  };
  const el = <T>(id: string) => editor.deck.slides[0]!.elements.find((e) => e.id === id) as T;
  return { editor, tools, run, el };
}

it("切り抜いた画像の範囲を元画像のpxで囲み、空いている側の説明文へ線でつなぐ", () => {
  const { run, el } = setup();
  run([
    { type: "addSlide", id: "s" },
    // 元画像の左半分（500×500px）だけを 250×250pt で表示する。
    {
      type: "addContent",
      slideId: "s",
      content: { type: "image", id: "img", assetId: "shot", x: 40, y: 100, width: 250, crop: { x: 0, y: 0, width: 500, height: 500 } },
    },
    { type: "annotateImage", id: "c1", imageId: "img", region: { x: 100, y: 200, width: 200, height: 100 }, label: { text: "保存ボタン" } },
  ]);
  const box = el<ShapeElement>("c1");
  expect(box.frame).toMatchObject({ x: points(40 + 50), y: points(100 + 100), cx: points(100), cy: points(50) });
  expect(box.attachedTo).toEqual({ elementId: "img", region: { x: 10000, y: 40000, width: 20000, height: 20000 } });
  expect(box.fill).toEqual({ kind: "none" });
  const label = el<ShapeElement>("c1.label");
  expect(label.frame.x).toBe(points(40 + 250 + 24));
  const link = el<ShapeElement>("c1.link");
  expect(link.connections).toMatchObject({ start: { elementId: "c1" }, end: { elementId: "c1.label" } });
});

it("画像を動かすと囲みが同じ箇所へ移り、説明文への線も囲みに追従する", () => {
  const { run, el } = setup();
  run([
    { type: "addSlide", id: "s" },
    { type: "addContent", slideId: "s", content: { type: "image", id: "img", assetId: "shot", x: 40, y: 100, width: 400 } },
    {
      type: "annotateImage",
      id: "c1",
      imageId: "img",
      region: { x: 0, y: 0, width: 100, height: 100 },
      label: { text: "左上", x: 600, y: 100 },
    },
  ]);
  const before = lineEndpoints(el<ShapeElement>("c1.link")).start;
  run([{ type: "updateContent", elementId: "img", y: 200 }]);
  expect(el<ShapeElement>("c1").frame.y).toBe(points(200));
  const after = lineEndpoints(el<ShapeElement>("c1.link")).start;
  expect(after.y - before.y).toBe(points(100));
  expect(el<ImageElement>("img").frame.y).toBe(points(200));
});

it("元画像の外の範囲と、画像以外の対象を拒否する", () => {
  const { editor, tools } = setup();
  const error = (edits: unknown[]) =>
    toolError(tools.execute("propose_edits", { baseVersion: editor.version, label: "x", edits })).error as string;
  const base = [
    { type: "addSlide", id: "s" },
    { type: "addContent", slideId: "s", content: { type: "image", id: "img", assetId: "shot", x: 0, y: 0, width: 100 } },
  ];
  expect(error([...base, { type: "annotateImage", id: "c", imageId: "img", region: { x: 900, y: 0, width: 200, height: 10 } }])).toContain(
    "1000×500px",
  );
  expect(error([...base, { type: "annotateImage", id: "c", imageId: "s", region: { x: 0, y: 0, width: 10, height: 10 } }])).toContain(
    "image element ID",
  );
  // 登録画像のIDと取り違えたときは、スライド上の画像要素のIDを示す。
  expect(error([...base, { type: "annotateImage", id: "c", imageId: "shot", region: { x: 0, y: 0, width: 10, height: 10 } }])).toContain(
    "shot identifies a registered image asset. Image elements: img (s)",
  );
});

it("SVG原本を持つ画像では、cropとannotateImageの範囲と検査を、どれも原本のpxで扱う", () => {
  const deck = createEmptyDeck();
  // 原本は30×20px、代替PNGは1500×1000px。LLMが指定するpxは原本の寸法に揃える。
  deck.assets.push(
    { id: "png", kind: "image", uri: "asset:png", mimeType: "image/png", pixelWidth: 1500, pixelHeight: 1000 },
    { id: "svg", kind: "image", uri: "asset:svg", mimeType: "image/svg+xml", pixelWidth: 30, pixelHeight: 20 },
  );
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const run = (edits: unknown[]) => {
    const result = toolValue(tools.execute("propose_edits", { baseVersion: editor.version, label: "SVG", edits }));
    if (result.error) throw new Error(JSON.stringify(result));
    expect(tools.accept(result.proposalId).ok).toBe(true);
  };
  run([
    { type: "addSlide", id: "s" },
    {
      type: "addContent",
      slideId: "s",
      content: {
        type: "image",
        id: "icon",
        assetId: "png",
        vectorAssetId: "svg",
        x: 0,
        y: 0,
        width: 300,
        crop: { x: 0, y: 0, width: 30, height: 10 },
      },
    },
    { type: "annotateImage", id: "c", imageId: "icon", region: { x: 15, y: 0, width: 15, height: 10 } },
  ]);
  const el = <T>(id: string) => editor.deck.slides[0]!.elements.find((e) => e.id === id) as T;
  expect(el<ImageElement>("icon").frame).toMatchObject({ cx: points(300), cy: points(100) });
  expect(el<ShapeElement>("c").attachedTo?.region).toEqual({ x: 50000, y: 0, width: 50000, height: 50000 });
  expect(el<ShapeElement>("c").frame).toMatchObject({ x: points(150), y: 0, cx: points(150), cy: points(100) });
  // 原本の範囲を超える指定は、原本の寸法で拒否する。
  const error = toolError(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "x",
      edits: [{ type: "annotateImage", id: "d", imageId: "icon", region: { x: 20, y: 0, width: 20, height: 5 } }],
    }),
  ).error as string;
  expect(error).toContain("30×20px");
  // 枠を伸ばすと、検査は原本のpxで表示範囲を示す。
  expect(
    editor.transact({
      operations: [
        { type: "setElementProps", elementId: "icon", props: { frame: { ...el<ImageElement>("icon").frame, cy: points(300) } } },
      ],
    }).ok,
  ).toBe(true);
  const [issue] = inspectSlide(editor.deck, "s").issues.filter((i) => i.code === "image-distorted");
  expect(issue?.message).toContain("30×10px");
});

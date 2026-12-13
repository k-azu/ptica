// @vitest-environment happy-dom
import { SlideCanvas } from "@ptica/canvas";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/core";
import { officeExtension } from "@ptica/extension-office";
import { officeCanvasOptions } from "@ptica/extension-office/canvas";
import { createSlide as createDrawingSlide, createFreeform } from "@ptica/extension-office/model";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";

it("SDKの星形を同じEditorのCanvasで調整し、Undo・コピー・ネイティブPPTXに反映する", async () => {
  const sdk = createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("star", "rect", createFrame(100000, 100000, 2000000, 1600000))]));
  const editor = sdk.createEditor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor, ...officeCanvasOptions, writeClipboard: async () => {} });
  const path = (host: Element) => host.querySelector('.cx-element[data-element-id="star"] path')!.getAttribute("d");
  const sdkPath = () => path(sdk.renderSlide(editor.deck, "s", { document, width: canvas.view.width }));
  const xml = async () => strFromU8(unzipSync((await sdk.exportPptx(editor.deck)).data)["ppt/slides/slide1.xml"]!);
  try {
    const rectangle = path(root);
    expect(
      editor.transact({
        operations: editor.command("office.setGeometry", { elementId: "star", shape: { geometry: "star5", adjustments: { adj: 19098 } } }),
      }).ok,
    ).toBe(true);
    const initial = sdkPath();
    expect(initial).not.toBe(rectangle);
    expect(path(root)).toEqual(initial);
    canvas.select(["star"]);
    const handle = root.querySelector<HTMLElement>('[data-handle="adjust:0"]')!;
    expect(handle).toBeTruthy();
    handle.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    const edited = sdkPath();
    expect(edited).not.toBe(initial);
    expect(path(root)).toEqual(edited);
    expect(editor.deck.slides[0]!.elements[0]).toMatchObject({ geometry: "rect", geometryExtension: { data: { geometry: "star5" } } });
    const slideXml = await xml();
    expect(slideXml).toContain('prst="star5"');
    const shape = editor.drawingDeck().slides[0]!.elements[0]!;
    if (shape.type !== "shape") throw new Error("星形がありません");
    expect(shape.adjustments.adj).not.toBe(19098);
    expect(slideXml).toContain(`name="adj" fmla="val ${shape.adjustments.adj}"`);
    canvas.undo();
    expect(path(root)).toEqual(initial);
    expect(await xml()).toContain('fmla="val 19098"');
    canvas.redo();
    expect(path(root)).toEqual(edited);
    canvas.clipboard.copySelection();
    canvas.clipboard.pasteElements(canvas.clipboard.elementClipboard!);
    expect(editor.deck.slides[0]!.elements[1]).toMatchObject({ geometry: "rect", geometryExtension: { data: { geometry: "star5" } } });
  } finally {
    canvas.dispose();
    root.remove();
  }
});

it("拡張が作成した自由曲線を空のCanvasに挿入し、保存用スロットのままスライドを複製・Undoする", () => {
  const sdk = createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    editor = sdk.createEditor(createEmptyDeck());
  const canvas = new SlideCanvas(document.createElement("div"), { editor, ...officeCanvasOptions, writeClipboard: async () => {} });
  const curve = createFreeform("curve", [
    { x: 0, y: 0, outgoing: { x: 30000, y: 10000 } },
    { x: 100000, y: 100000 },
  ]);
  try {
    canvas.insertElement(curve);
    expect(editor.deck.slides[0]!.elements[0]).toMatchObject({ geometryExtension: { data: { customGeometry: curve.customGeometry } } });
    canvas.undo();
    expect(editor.deck.slides).toEqual([]);
    canvas.redo();
    canvas.selectSlide(0);
    canvas.clipboard.copySlides();
    expect(canvas.clipboard.slideClipboard).toBeTruthy();
    canvas.clipboard.pasteSlides(canvas.clipboard.slideClipboard!);
    expect(editor.deck.slides).toHaveLength(2);
    expect(editor.deck.slides[1]!.elements[0]).toMatchObject({ geometryExtension: { data: { customGeometry: curve.customGeometry } } });
    canvas.undo();
    expect(editor.deck.slides).toHaveLength(1);
    canvas.insertSlides({ deck: { ...createEmptyDeck(), slides: [createDrawingSlide("src", [curve])] }, images: {} }, ["src"]);
    expect(editor.deck.slides).toHaveLength(2);
    expect(editor.deck.slides[1]!.elements[0]).toMatchObject({ geometryExtension: { data: { customGeometry: curve.customGeometry } } });
    canvas.startVertexEditing(editor.deck.slides[1]!.elements[0]!.id);
  } finally {
    canvas.dispose();
  }
});

it("図形と背景の描画属性を順に変更し、提案・確定・Undoで正本の拡張データを保つ", () => {
  const sdk = createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("star", "rect", createFrame(0, 0, 3000000, 2000000))]));
  const editor = sdk.createEditor(deck);
  const paint = {
    kind: "gradient" as const,
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb" as const, value: "112233" } },
      { position: 100000, color: { kind: "rgb" as const, value: "CCDDEE" } },
    ],
    path: { kind: "rect" as const, focus: { left: 25000, top: 50000, right: 75000, bottom: 50000 } },
  };
  const operations = editor.storeDrawingOperations([
    { type: "setElementProps", elementId: "star", props: { geometry: "star5" } },
    { type: "setElementProps", elementId: "star", props: { adjustments: { adj: 20000 } } },
    { type: "setSlideProps", slideId: "s", props: { background: paint } },
  ]);
  const proposal = editor.propose({ operations, baseVersion: editor.version, origin: "user" });
  expect(proposal.preview).toBeTruthy();
  expect(editor.drawingDeck(proposal.preview!).slides[0]!.elements[0]).toMatchObject({ geometry: "star5", adjustments: { adj: 20000 } });
  expect(editor.deck.slides[0]!.elements[0]).not.toHaveProperty("geometryExtension");
  expect(editor.accept(proposal).ok).toBe(true);
  expect(editor.deck.slides[0]!.background).toHaveProperty("extension");
  expect(editor.drawingDeck().slides[0]!.background).toEqual(paint);
  expect(
    editor.transact({
      operations: editor.storeDrawingOperations([
        { type: "setElementProps", elementId: "star", props: { geometry: "ellipse", adjustments: {} } },
      ]),
    }).ok,
  ).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]).not.toHaveProperty("geometryExtension");
  editor.undo();
  expect(editor.drawingDeck().slides[0]!.elements[0]).toMatchObject({ geometry: "star5", adjustments: { adj: 20000 } });
});

it("調整ツールを追加しないCanvasでもSDKの星形を描画し、保存用の正本を取り出せる", async () => {
  const sdk = createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(0, 0, 1800000, 1200000))]));
  const editor = sdk.createEditor(deck);
  expect(
    editor.transact({ operations: editor.command("office.setGeometry", { elementId: "shape", shape: { geometry: "star5" } }) }).ok,
  ).toBe(true);
  const root = document.createElement("div");
  const canvas = new SlideCanvas(root, { editor });
  try {
    const path = (view: Element) => view.querySelector('.cx-element[data-element-id="shape"] path')!.getAttribute("d");
    expect(path(root)).toEqual(path(sdk.renderSlide(editor.deck, "s", { document, width: canvas.view.width })));
    expect((await canvas.output.prepareDocument()).deck).toEqual(editor.deck);
  } finally {
    canvas.dispose();
  }
});

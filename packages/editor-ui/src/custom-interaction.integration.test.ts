// @vitest-environment happy-dom

import { SlideCanvas } from "@ptica/canvas";
import { Editor, ExtensionRegistry, locateElement } from "@ptica/extension-office/app-api";
import { type CustomElement, createDeck, createFrame, createSlide, JsonValue } from "@ptica/extension-office/model";
import { CustomRendererRegistry } from "@ptica/renderer/adapter";
import { afterEach, expect, it } from "vitest";

let canvas: SlideCanvas | undefined;
afterEach(() => {
  canvas?.dispose();
  canvas = undefined;
  document.body.replaceChildren();
});
const extension = "test:interactive";
function customEditor(data: JsonValue = {}) {
  const deck = createDeck();
  const element: CustomElement = {
    type: "custom",
    id: "custom",
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension,
    dataVersion: 1,
    data,
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [element]));
  return new Editor(deck, { extensions: new ExtensionRegistry({ elements: [{ id: extension, version: 1, schema: JsonValue }] }) });
}
const customData = (editor: Editor) => (locateElement(editor.deck, "custom")!.element as CustomElement).data;
function sample(captureData?: () => Promise<JsonValue>) {
  const root = document.createElement("div");
  document.body.append(root);
  const renderers = new CustomRendererRegistry([
    {
      id: extension,
      version: 1,
      interactive: true,
      create(_el, ctx) {
        const node = ctx.document.createElement("div");
        node.tabIndex = 0;
        node.textContent = "内部";
        return {
          element: node,
          ...(captureData ? { captureData } : {}),
          update() {},
          dispose() {
            node.remove();
          },
        };
      },
    },
  ]);
  canvas = new SlideCanvas(root, { customRenderers: renderers, editor: customEditor() });
  canvas.select(["custom"]);
  return { root, canvas };
}
/** A capture that the test finishes or fails later. */
function pendingCapture() {
  let resolve!: (value: JsonValue) => void;
  let reject!: (error: Error) => void;
  const promise = new Promise<JsonValue>((done, fail) => {
    resolve = done;
    reject = fail;
  });
  return { capture: { resolve, reject }, ...sample(() => promise) };
}
it("独自要素のハンドルからリサイズ・回転でき、Undoで戻せる", () => {
  const { root, canvas } = sample();
  const before = canvas.editor.deck;
  const surface = root.querySelector(".pg-canvas")!;
  const pointer = (type: string, target: Element, x: number, y: number) =>
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, button: 0, pointerId: 1, clientX: x, clientY: y, altKey: true }));
  const handle = root.querySelector('[data-handle="shape:se"]')!;
  expect(handle).not.toBeNull();
  pointer("pointerdown", handle, 100, 100);
  pointer("pointermove", surface, 140, 130);
  pointer("pointerup", surface, 140, 130);
  expect(locateElement(canvas.editor.deck, "custom")!.element.frame.cx).toBeGreaterThan(1000000);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
  const rotate = root.querySelector('[data-handle="rotate"]')!;
  pointer("pointerdown", rotate, 50, -20);
  pointer("pointermove", surface, 110, 50);
  pointer("pointerup", surface, 110, 50);
  expect(locateElement(canvas.editor.deck, "custom")!.element.frame.rot).not.toBe(0);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
});
it("内部操作中のキーを文書操作へ渡さず、Escapeで通常の選択へ戻る", () => {
  const { root, canvas } = sample();
  const before = canvas.editor.deck;
  expect(canvas.startCustomInteraction("custom")).toBe(true);
  const inner = root.querySelector<HTMLElement>('[data-custom-interactive="true"] > div')!;
  expect(inner.inert).toBe(false);
  inner.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
  expect(canvas.editor.deck).toBe(before);
  inner.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  expect(canvas.state.mode).toEqual({ kind: "select" });
  expect(root.querySelector('[data-handle="shape:se"]')).not.toBeNull();
  expect(root.querySelector<HTMLElement>('[data-custom-interactive="false"] > div')!.inert).toBe(true);
});

it("表示状態を明示的に保存し、一度のUndo/Redoで戻せる", async () => {
  const { canvas } = sample(async () => ({ minimum: 30 }));
  const before = canvas.editor.deck;
  expect(await canvas.saveCustomState("custom")).toBe(true);
  expect((locateElement(canvas.editor.deck, "custom")!.element as CustomElement).data).toEqual({ minimum: 30 });
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
  canvas.redo();
  expect((locateElement(canvas.editor.deck, "custom")!.element as CustomElement).data).toEqual({ minimum: 30 });
});
it("saves a state beside what others changed while it was read, and not over a change of the element itself", async () => {
  let resolve!: (value: JsonValue) => void;
  const { canvas } = sample(
    () =>
      new Promise((done) => {
        resolve = done;
      }),
  );
  const saved = canvas.saveCustomState("custom");
  expect(canvas.execute([{ type: "setSlideProps", slideId: "s", props: { notes: "更新" } }])).toBe(true);
  resolve({ minimum: 30 });
  expect(await saved).toBe(true);
  expect(canvas.editor.deck.slides[0]!.notes).toBe("更新");
  const refused = canvas.saveCustomState("custom");
  expect(canvas.execute([{ type: "setCustomData", elementId: "custom", dataVersion: 1, data: { minimum: 50 } }])).toBe(true);
  const changed = canvas.editor.deck;
  resolve({ minimum: 40 });
  expect(await refused).toBe(false);
  expect(canvas.editor.deck).toBe(changed);
});

it("does not write a capture into a document opened while it was pending", async () => {
  for (const preserveView of [false, true]) {
    const { capture, canvas } = pendingCapture();
    const pending = canvas.saveCustomState("custom");
    const next = customEditor({ value: "next" });
    expect(next.version).toBe(canvas.editor.version);
    canvas.setDocument(next, {}, { preserveView });
    const before = next.deck;
    capture.resolve({ value: "old" });
    expect(await pending).toBe(false);
    expect(next.deck).toBe(before);
    expect(next.canUndo).toBe(false);
    canvas.dispose();
  }
});
it("does not write a capture after the same editor is connected again", async () => {
  const { capture, canvas } = pendingCapture();
  const pending = canvas.saveCustomState("custom");
  const editor = canvas.editor;
  canvas.setDocument(editor, {}, { preserveView: true });
  capture.resolve({ value: "old" });
  expect(await pending).toBe(false);
  expect(customData(editor)).toEqual({});
  expect(editor.canUndo).toBe(false);
});
it("does not write a capture after the canvas is disposed", async () => {
  const { capture, canvas } = pendingCapture();
  const pending = canvas.saveCustomState("custom");
  const editor = canvas.editor;
  canvas.dispose();
  capture.resolve({ value: "old" });
  expect(await pending).toBe(false);
  expect(customData(editor)).toEqual({});
});
it("keeps a late failure for a replaced document off the status line", async () => {
  const { capture, canvas } = pendingCapture();
  const pending = canvas.saveCustomState("custom");
  canvas.setDocument(customEditor(), {}, { preserveView: true });
  const status = canvas.view.layout.status.textContent;
  capture.reject(new Error("capture failed"));
  expect(await pending).toBe(false);
  expect(canvas.view.layout.status.textContent).toBe(status);
});

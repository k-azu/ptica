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
function sample(captureData?: () => Promise<JsonValue>) {
  const deck = createDeck();
  const element: CustomElement = {
    type: "custom",
    id: "custom",
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:interactive",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [element]));
  const root = document.createElement("div");
  document.body.append(root);
  const renderers = new CustomRendererRegistry([
    {
      id: element.extension,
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
  canvas = new SlideCanvas(root, {
    customRenderers: renderers,
    editor: new Editor(deck, {
      extensions: new ExtensionRegistry({ elements: [{ id: element.extension, version: 1, schema: JsonValue }] }),
    }),
  });
  canvas.select([element.id]);
  return { root, canvas };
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
  expect(canvas.customInteractionId).toBeNull();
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
it("状態取得中に文書が更新された場合は古い状態を書き込まない", async () => {
  let resolve!: (value: JsonValue) => void;
  const { canvas } = sample(
    () =>
      new Promise((done) => {
        resolve = done;
      }),
  );
  const pending = canvas.saveCustomState("custom");
  expect(canvas.execute([{ type: "setSlideProps", slideId: "s", props: { notes: "更新" } }])).toBe(true);
  const moved = canvas.editor.deck;
  resolve({ minimum: 30 });
  expect(await pending).toBe(false);
  expect(canvas.editor.deck).toBe(moved);
});

// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { type CanvasPlugin, type CanvasPluginUpdate, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});
function deck() {
  const result = createEmptyDeck();
  result.slides.push(
    createSlide("s", [createTextBox("t", createFrame(0, 0, 2000000, 1000000), createTextBody([createParagraph([createTextRun("本文")])]))]),
  );
  return result;
}
function mount(plugins: CanvasPlugin[], editor = new Editor(deck()), onPluginError?: (id: string, error: unknown) => void) {
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor, plugins, ...(onPluginError ? { onPluginError } : {}) });
  canvases.push(canvas);
  return { canvas, root };
}
function key(root: Element, value = "F8", init: KeyboardEventInit = {}) {
  const event = new KeyboardEvent("keydown", { key: value, bubbles: true, cancelable: true, ...init });
  (root.querySelector(".pg-canvas") ?? root).dispatchEvent(event);
  return event;
}
it("優先順位と登録順で処理し、消費したキーを後続や標準操作へ渡さない", () => {
  const calls: string[] = [];
  const plugin = (id: string, priority: number, handled: boolean): CanvasPlugin => ({
    id,
    priority,
    create: () => ({
      handleKeyDown: () => {
        calls.push(id);
        return handled;
      },
      dispose() {},
    }),
  });
  const { root } = mount([plugin("last", 0, false), plugin("first", 10, false), plugin("second", 10, true)]);
  expect(key(root).defaultPrevented).toBe(true);
  expect(calls).toEqual(["first", "second"]);
});
it("本文編集中のキーも共通の入口で処理し、書式をUndoできる", () => {
  const { canvas, root } = mount([
    {
      id: "bold",
      create: ({ canvas }) => ({
        handleKeyDown(event) {
          if (event.key !== "F8") return false;
          canvas.formatSelection({ bold: true });
          return true;
        },
        dispose() {},
      }),
    },
  ]);
  canvas.startEditing("t");
  canvas.setEditingSelection(0, 1);
  const text = root.querySelector(".cx-text")!;
  const event = new KeyboardEvent("keydown", { key: "F8", bubbles: true, cancelable: true });
  text.dispatchEvent(event);
  expect(event.defaultPrevented).toBe(true);
  const element = canvas.editor.deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && element.text!.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  expect(canvas.editor.canUndo).toBe(true);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(new Editor(deck()).deck);
});
it("IME・提案表示・外部UIの入力をプラグインに渡さない", () => {
  let count = 0;
  const { canvas, root } = mount([
    {
      id: "keys",
      create: () => ({
        handleKeyDown: () => {
          count++;
          return true;
        },
        dispose() {},
      }),
    },
  ]);
  key(root, "F8", { isComposing: true });
  const input = document.createElement("input");
  root.querySelector(".pg-stage")!.append(input);
  key(input);
  const outside = document.createElement("div");
  document.body.append(outside);
  key(outside);
  const proposal = canvas.editor.propose({
    baseVersion: 0,
    operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "提案" } }],
  });
  canvas.showProposal({ id: "p", label: "提案", proposal });
  key(root);
  expect(count).toBe(0);
});
it("同じEditorの複数ビューで状態と表示層を分け、文書・選択・交換を通知する", () => {
  const histories: CanvasPluginUpdate[][] = [];
  let disposed = 0;
  const plugin: CanvasPlugin = {
    id: "badge",
    create({ layer }) {
      const changes: CanvasPluginUpdate[] = [];
      histories.push(changes);
      layer.textContent = String(histories.length);
      return {
        update: (change) => {
          changes.push(change);
        },
        dispose: () => {
          disposed++;
        },
      };
    },
  };
  const editor = new Editor(deck()),
    a = mount([plugin], editor),
    b = mount([plugin], editor);
  a.canvas.select(["t"]);
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "更新" } }] });
  expect(histories.every((events) => events.some((event) => event.kind === "document"))).toBe(true);
  expect(a.root.querySelector("[data-canvas-plugin]")!.textContent).toBe("1");
  expect(b.root.querySelector("[data-canvas-plugin]")!.textContent).toBe("2");
  a.canvas.setDocument(new Editor(deck()), {});
  expect(histories[0]!.some((event) => event.kind === "replace")).toBe(true);
  a.canvas.dispose();
  a.canvas.dispose();
  expect(disposed).toBe(1);
  b.canvas.dispose();
  expect(disposed).toBe(2);
});
it("拡張の例外を隔離し、破棄の失敗でも全リソースを解放する", () => {
  const errors: string[] = [],
    disposed: string[] = [];
  const { canvas, root } = mount(
    [
      {
        id: "bad",
        create: () => ({
          update() {
            throw new Error("更新失敗");
          },
          dispose() {
            disposed.push("bad");
            throw new Error("破棄失敗");
          },
        }),
      },
      {
        id: "good",
        create: () => ({
          dispose() {
            disposed.push("good");
          },
        }),
      },
    ],
    new Editor(deck()),
    (id) => {
      errors.push(id);
    },
  );
  expect(errors).toEqual(["bad", "bad"]);
  expect(root.querySelector('[data-canvas-plugin="bad"]')).toBeNull();
  canvas.dispose();
  expect(disposed).toEqual(["bad", "good"]);
});
it("rejects a duplicate plugin ID before changing the host's DOM", () => {
  const root = document.createElement("div");
  root.textContent = "元の表示";
  const plugin: CanvasPlugin = { id: "same", create: () => ({ dispose() {} }) };
  expect(() => new SlideCanvas(root, { editor: new Editor(deck()), plugins: [plugin, plugin] })).toThrow(
    "The plugin ID is invalid or used twice: same",
  );
  expect(root.textContent).toBe("元の表示");
});

it.each(["view", "keydown"])("%sの処理中にCanvasを破棄したら後続のプラグインを呼ばない", (kind) => {
  let armed = false,
    calls = 0,
    disposed = 0;
  const { canvas, root } = mount([
    {
      id: "close",
      create: ({ canvas }) => ({
        update() {
          if (armed && kind === "view") canvas.dispose();
        },
        handleKeyDown() {
          if (armed && kind === "keydown") canvas.dispose();
          return false;
        },
        dispose() {},
      }),
    },
    {
      id: "later",
      create: () => ({
        update() {
          if (armed) calls++;
        },
        handleKeyDown() {
          calls++;
          return false;
        },
        dispose() {
          disposed++;
        },
      }),
    },
  ]);
  armed = true;
  if (kind === "view") canvas.refresh();
  else key(root);
  expect(disposed).toBe(1);
  expect(calls).toBe(0);
});

// @vitest-environment happy-dom
// 公開APIだけで作る独自の書式パネルの試作。標準UI（@ptica/editor-ui）を使わずに組めることを確かめる。
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  frameCapabilities,
  resolveColor,
  selectionFormat,
  setElementFrame,
  setSelectionFill,
  textFormat,
  themedDeck,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { type CanvasChange, createDocumentEditor, SlideCanvas, type SlideCanvasOptions } from "./index.ts";

function sample(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: { kind: "solid", color: { kind: "rgb", value: "FF0000" } } }),
      createShape("b", "rect", createFrame(0, 0, 1000000, 1000000), { fill: { kind: "solid", color: { kind: "rgb", value: "00FF00" } } }),
      createTable("t", createFrame(0, 2000000, 2000000, 1000000), 2, 2),
      createTextBox("x", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("本文")])])),
    ]),
  );
  return deck;
}

/** アプリが書く想定の書式パネル。 */
function mountPanel(host: HTMLElement, canvas: SlideCanvas) {
  const color = document.createElement("input");
  const x = document.createElement("input");
  const rotate = document.createElement("input");
  host.append(color, x, rotate);
  const update = () => {
    const format = selectionFormat(canvas.editor.deck, canvas.state.selection);
    color.hidden = !format.fill;
    if (format.fill?.value.kind === "solid")
      color.value = resolveColor(format.fill.value.color, themedDeck(canvas.editor.deck, canvas.state.slideId).theme);
    color.dataset.mixed = String(!!format.fill?.mixed);
    const single = format.elements.length === 1 ? format.elements[0] : undefined;
    x.hidden = !single;
    if (single) x.value = String(single.frame.x);
    rotate.hidden = !single || !frameCapabilities(single).rotate;
  };
  color.onchange = () => {
    const fill = { kind: "solid", color: { kind: "rgb", value: color.value } } as const;
    canvas.execute(setSelectionFill(canvas.editor.deck, canvas.state.selection, fill), "塗りの変更");
  };
  x.onchange = () => {
    canvas.execute(setElementFrame(canvas.editor.deck, canvas.state.selection[0]!, { x: Number(x.value) }), "位置の変更");
  };
  const stop = canvas.subscribe(update);
  update();
  return { color, x, rotate, stop };
}

let canvas: SlideCanvas | undefined;
afterEach(() => {
  canvas?.dispose();
  canvas = undefined;
  document.body.replaceChildren();
});

function setup() {
  const root = document.createElement("div");
  const host = document.createElement("aside");
  document.body.append(root, host);
  canvas = new SlideCanvas(root, { editor: createDocumentEditor(sample(), { document }) });
  return { canvas, panel: mountPanel(host, canvas) };
}
const change = (input: HTMLInputElement, value: string) => {
  input.value = value;
  input.onchange?.(new Event("change"));
};

it("tells subscribers what changed, so that a panel can skip a slide order change or a drag", () => {
  const root = document.createElement("div");
  document.body.append(root);
  const deck = sample();
  deck.slides.push(createSlide("s2", []));
  canvas = new SlideCanvas(root, { editor: createDocumentEditor(deck, { document }) });
  const changes: unknown[] = [];
  const states: CanvasChange["state"][] = [];
  canvas.subscribe(({ state, ...change }) => {
    changes.push(change);
    states.push(state);
  });
  canvas.select(["a"]);
  expect(changes).toEqual([{ kind: "view", orderOnly: false, dragging: false }]);
  // Each notification carries the state of its round.
  expect(states[0]).toEqual(canvas.state);
  expect(states[0]!.selection).toEqual(["a"]);
  changes.length = 0;
  canvas.execute([{ type: "moveSlide", slideId: "s2", index: 0 }], "Move slide");
  expect(changes).toEqual([{ kind: "view", orderOnly: true, dragging: false }]);
  changes.length = 0;
  canvas.setFormatBrush("once");
  expect(changes).toEqual([{ kind: "state" }]);
});

it("選択に合わせて欄の表示と値が変わる", () => {
  const { canvas, panel } = setup();
  canvas.select(["a"]);
  expect(panel.color.value).toBe("FF0000");
  expect(panel.color.dataset.mixed).toBe("false");
  canvas.select(["a", "b"]);
  expect(panel.color.dataset.mixed).toBe("true");
  expect(panel.x.hidden).toBe(true);
  canvas.select(["t"]);
  expect(panel.color.hidden).toBe(true);
  expect(panel.rotate.hidden).toBe(true);
});

it("欄の変更が1回のUndoで戻り、表示も更新される", () => {
  const { canvas, panel } = setup();
  canvas.select(["a", "b"]);
  change(panel.color, "0000FF");
  expect(panel.color.dataset.mixed).toBe("false");
  canvas.undo();
  expect(panel.color.dataset.mixed).toBe("true");
});

it("位置の変更を文書へ反映する", () => {
  const { canvas, panel } = setup();
  canvas.select(["a"]);
  change(panel.x, "500");
  expect(canvas.state.selection).toEqual(["a"]);
  expect(panel.x.value).toBe("500");
});

it("提案の表示中は書式の変更で文書を変えない", () => {
  const { canvas, panel } = setup();
  canvas.select(["a"]);
  const proposal = canvas.editor.propose({
    baseVersion: canvas.editor.version,
    operations: [{ type: "setElementProps", elementId: "a", props: { name: "提案" } }],
  });
  canvas.showProposal({ id: "p", label: "提案", proposal });
  canvas.select(["a"]);
  const before = canvas.editor.deck;
  change(panel.x, "700");
  expect(canvas.editor.deck).toBe(before);
  expect(canvas.execute(setElementFrame(before, "a", { x: 700 }), "直接の確定")).toBe(false);
  expect(canvas.editor.deck).toBe(before);
});

it("連続した変更を1回のUndoにまとめられる", () => {
  const { canvas } = setup();
  canvas.select(["a"]);
  const before = canvas.editor.deck;
  for (const x of [10, 20, 30]) canvas.execute(setElementFrame(canvas.editor.deck, "a", { x }), "位置の変更", "drag:a");
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
});

it("文字の書式の現在の値と混在を読める", () => {
  const { canvas } = setup();
  canvas.select(["x"]);
  const format = textFormat(canvas.editor.deck, canvas.text.targets());
  expect(format?.style.bold).toBe(false);
  expect(format?.mixed.size).toBe(0);
  canvas.text.format({ bold: true });
  expect(textFormat(canvas.editor.deck, canvas.text.targets())?.style.bold).toBe(true);
  expect(textFormat(canvas.editor.deck, [])).toBeNull();
});

it("文書を入れ替えてもパネルは新しい文書を読む", () => {
  const { canvas, panel } = setup();
  canvas.select(["a"]);
  canvas.setDocument(createDocumentEditor(sample(), { document }), {});
  expect(panel.x.hidden).toBe(true);
  canvas.select(["b"]);
  expect(panel.color.value).toBe("00FF00");
});

it("入力中は次に入力する文字の書式を読める", () => {
  const { canvas } = setup();
  canvas.select(["x"]);
  canvas.startEditing("x");
  canvas.text.setSelection(1, 1);
  canvas.text.format({ bold: true });
  expect(canvas.text.currentFormat()?.style.bold).toBe(true);
  expect(textFormat(canvas.editor.deck, canvas.text.targets())?.style.bold).toBe(false);
  canvas.exitMode("text");
});

function openMenu(root: HTMLElement): string[] {
  root
    .querySelector(".pg-stage")!
    .dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 1, clientY: 1 }));
  return [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].map((item) => item.textContent ?? "");
}

function mount(options: Partial<SlideCanvasOptions>) {
  const root = document.createElement("div");
  document.body.append(root);
  canvas = new SlideCanvas(root, { editor: createDocumentEditor(sample(), { document }), ...options });
  return { root, canvas };
}

it("表示する文言を差し替えられる", () => {
  const { root, canvas } = mount({
    translate: (text) => (text === "テキストを挿入" ? "Insert text" : text === "保存しました" ? "Saved" : text),
  });
  expect(openMenu(root)).toContain("Insert text");
  canvas.setStatus("保存しました");
  expect(root.querySelector(".pg-status")?.textContent).toBe("Saved");
});

it("既定の右クリックメニューを変更・無効化できる", () => {
  const changed = mount({ contextMenu: (items) => [...items, { label: "独自の操作" }] });
  expect(openMenu(changed.root)).toContain("独自の操作");
  changed.canvas.dispose();
  const disabled = mount({ contextMenu: false });
  const surface = disabled.root.querySelector(".pg-stage")!;
  const event = new MouseEvent("contextmenu", { bubbles: true, cancelable: true });
  surface.dispatchEvent(event);
  expect(event.defaultPrevented).toBe(false);
  expect(disabled.root.querySelector('[role="menuitem"]')).toBeNull();
});

it("lets a host place its menu items next to default items by id", () => {
  const { root } = mount({
    contextMenu: (items) => {
      const index = items.findIndex((item) => item?.id === "insert-text");
      return [...items.slice(0, index + 1), { id: "insert-chart", label: "Insert chart" }, ...items.slice(index + 1)];
    },
  });
  const labels = openMenu(root);
  const at = labels.indexOf("テキストを挿入");
  expect(labels.slice(at, at + 3)).toEqual(["テキストを挿入", "Insert chart", "画像を挿入"]);
});

it("tells subscribers about zoom, replaced documents, proposals and find matches", () => {
  const { canvas } = mount({});
  const changes: { kind: string }[] = [];
  canvas.subscribe(({ state: _, ...change }) => changes.push(change));
  canvas.view.setZoom(2);
  expect(changes.at(-1)).toEqual({ kind: "layout" });
  expect(canvas.state.view.zoom).toBe(2);
  changes.length = 0;
  const deck = sample();
  deck.slides[0]!.notes = "speaker note";
  canvas.setDocument(createDocumentEditor(deck, { document }), {}, { preserveView: true });
  expect(changes).toEqual([
    { kind: "replace", preserveView: true, imagesChanged: false },
    { kind: "view", orderOnly: false, dragging: false },
  ]);
  changes.length = 0;
  const proposal = canvas.editor.propose({
    baseVersion: canvas.editor.version,
    operations: [{ type: "setElementProps", elementId: "a", props: { name: "Proposal" } }],
  });
  canvas.showProposal({ id: "p", label: "Proposal", proposal });
  expect(changes[0]).toEqual({ kind: "proposal", id: "p" });
  expect(changes.at(-1)).toEqual({ kind: "view", orderOnly: false, dragging: false });
  canvas.showProposal(null);
  changes.length = 0;
  canvas.find.search("speaker", {});
  expect(changes.filter((change) => change.kind === "find-match")).toEqual([{ kind: "find-match", notes: true }]);
});

it("leaves room below the slide for host UI that covers the canvas", () => {
  const { root, canvas } = mount({});
  const space = root.querySelector<HTMLElement>(".pg-stage")!.firstElementChild as HTMLElement;
  const before = Number.parseFloat(space.style.marginBottom);
  const changes: unknown[] = [];
  canvas.subscribe(({ state: _, ...change }) => changes.push(change));
  canvas.view.setInsets({ bottom: 120 });
  expect(Number.parseFloat(space.style.marginBottom)).toBe(before + 120);
  expect(changes).toEqual([{ kind: "layout" }]);
  // A redraw keeps the inset.
  canvas.view.refresh();
  expect(Number.parseFloat(space.style.marginBottom)).toBe(before + 120);
  expect(() => canvas.view.setInsets({ bottom: -1 })).toThrow("A viewport inset must be");
});

it("handles keys only in its own area, and a host can apply them to its own UI", () => {
  const { canvas } = mount({});
  const button = document.createElement("button");
  document.body.append(button);
  canvas.select(["a"]);
  canvas.execute(setElementFrame(canvas.editor.deck, "a", { x: 100 }), "Move");
  const press = (key: string, init: KeyboardEventInit = {}) => {
    const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
    button.dispatchEvent(event);
    return event;
  };
  // Outside its area the canvas leaves keys to the host.
  expect(press("z", { ctrlKey: true }).defaultPrevented).toBe(false);
  expect(canvas.editor.canUndo).toBe(true);
  // The host applies the editing shortcuts to its button.
  expect(canvas.handleShortcut(press("z", { ctrlKey: true }))).toBe(true);
  expect(canvas.editor.canUndo).toBe(false);
  // State keys end a mode wherever the host forwards them, and a field takes its keys.
  canvas.setFormatBrush("sticky");
  expect(canvas.handleStateKey(press("Escape"))).toBe(true);
  expect(canvas.state.brush).toBeNull();
  const field = document.createElement("input");
  document.body.append(field);
  const typed = new KeyboardEvent("keydown", { key: "Delete", bubbles: true, cancelable: true });
  field.dispatchEvent(typed);
  expect(canvas.handleStateKey(typed)).toBe(true);
  expect(canvas.state.selection).toEqual(["a"]);
});

it("leaves a clipboard event to the part of the page that has the focus", () => {
  const { root, canvas } = mount({});
  canvas.select(["a"]);
  const copy = (target: Element) => {
    const event = new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: new DataTransfer() });
    target.dispatchEvent(event);
    return event;
  };
  const surface = root.querySelector<HTMLElement>(".pg-canvas")!;
  surface.focus();
  expect(copy(surface).defaultPrevented).toBe(true);
  // The DOM selection may stay in the canvas when another part of the page takes the focus.
  const button = document.createElement("button");
  document.body.append(button);
  button.focus();
  expect(copy(surface).defaultPrevented).toBe(false);
});

it("pastes slides from a paste event that a host's slide list received", () => {
  const { canvas } = mount({});
  canvas.clipboard.copySlides();
  const text = canvas.clipboard.slideClipboard!;
  const data = new DataTransfer();
  data.setData("text/plain", text);
  const paste = new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data });
  expect(canvas.clipboard.pasteSlidesFrom(paste)).toBe(true);
  expect(paste.defaultPrevented).toBe(true);
  expect(canvas.editor.deck.slides).toHaveLength(2);
  const none = new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: new DataTransfer() });
  expect(canvas.clipboard.pasteSlidesFrom(none)).toBe(false);
  expect(none.defaultPrevented).toBe(false);
});

it("標準の検索パネルを出さないとCtrl+Fをホストへ渡す", () => {
  const { root } = mount({ findPanel: false });
  expect(root.querySelector(".pg-find")).toBeNull();
  const event = new KeyboardEvent("keydown", { key: "f", ctrlKey: true, bubbles: true, cancelable: true });
  root.querySelector(".pg-canvas")!.dispatchEvent(event);
  expect(event.defaultPrevented).toBe(false);
});

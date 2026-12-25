// @vitest-environment happy-dom
// The context menus as a person finds them: what each kind of thing offers, in which order, and by the keyboard.
import {
  connectorKind,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type SlideElement,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it, vi } from "vitest";
import { beside } from "./context-menu.ts";
import { type MenuItem, SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  vi.restoreAllMocks();
  document.body.replaceChildren();
});

const at = (x: number) => createFrame(x * 1000000, 0, 900000, 900000);
const shape = (id: string, x: number) => createShape(id, "rect", at(x));
const textBox = () => createTextBox("t", at(1), createTextBody([createParagraph([createTextRun("あいう")])]));
const table = () => createTable("table", createFrame(0, 0, 3000000, 1500000), 2, 2);

function mount(elements: SlideElement[] = []) {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", elements));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck) });
  canvases.push(canvas);
  return { canvas, root };
}
/** A menu in one line: | separates its groups, and › opens a submenu. An item that cannot be used is in brackets. */
const line = (items: readonly (MenuItem | null)[]): string =>
  items
    .map((item) => {
      if (!item) return "|";
      const text = item.children ? `${item.label} ›` : [item.label, item.shortcut].filter(Boolean).join(" ");
      return item.disabled ? `(${text})` : text;
    })
    .join(", ");
const submenu = (canvas: SlideCanvas, id: string) => line(canvas.menu.items().find((item) => item?.id === id)!.children!);
const selectCells = (canvas: SlideCanvas, from: number, to: number) => {
  const [element] = canvas.editor.deck.slides[0]!.elements;
  if (element?.type !== "table") throw new Error("not a table");
  canvas.selectCells({ tableId: element.id, anchor: element.cells[from]!.id, focus: element.cells[to]!.id });
};
const menuOf = (root: HTMLElement) => root.querySelector<HTMLElement>('[role="menu"]');
const pressKey = (target: Element, key: string, options: KeyboardEventInit = {}) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options }));

describe("what the menus offer", () => {
  it("offers the same things on a shape in the same order, with their keys", () => {
    const { canvas } = mount([shape("a", 1)]);
    canvas.select(["a"]);
    expect(line(canvas.menu.items())).toBe(
      "切り取り Ctrl+X, コピー Ctrl+C, 貼り付け Ctrl+V, 書式をコピー Ctrl+Shift+C, (書式を貼り付け Ctrl+Shift+V), |, " +
        "複製 Ctrl+D, 削除 Delete, |, 重なり順 ›, 整列 ›, (グループ化 Ctrl+G), |, 画像としてコピー",
    );
    expect(submenu(canvas, "order")).toBe("最前面へ Ctrl+Shift+], 前へ Ctrl+], 後ろへ Ctrl+[, 最背面へ Ctrl+Shift+[");
    canvas.copyFormat();
    expect(canvas.menu.command("paste-format")!.disabled).toBe(false);
  });

  it("offers the rows, the columns and the merge of cells", () => {
    const { canvas } = mount([table()]);
    selectCells(canvas, 0, 1);
    expect(line(canvas.menu.items())).toBe(
      "切り取り Ctrl+X, コピー Ctrl+C, 貼り付け Ctrl+V, 内容を消す Delete, |, " +
        "行を上に追加, 行を下に追加, 行を削除, 2列を左に追加, 2列を右に追加, (2列を削除), |, セルを結合, 高さと幅をそろえる ›, |, 表を削除",
    );
    canvas.menu.command("merge-cells")!.run!();
    expect(line(canvas.menu.items())).toContain("(セルを結合), 結合を解除, ");
  });

  it("offers only what works on the selected text while text is edited", () => {
    const { canvas } = mount([textBox()]);
    canvas.startEditing("t");
    canvas.text.setSelection(0, 2);
    expect(line(canvas.menu.items())).toBe(
      "切り取り Ctrl+X, コピー Ctrl+C, 貼り付け Ctrl+V, 書式なしで貼り付け Ctrl+Shift+V, |, すべて選択 Ctrl+A",
    );
    canvas.text.setSelection(1, 1);
    expect(line(canvas.menu.items())).toMatch(/^\(切り取り Ctrl\+X\), \(コピー Ctrl\+C\), 貼り付け/);
  });

  it("offers what goes on the slide where nothing is", () => {
    const { canvas } = mount();
    expect(line(canvas.menu.items())).toBe("貼り付け Ctrl+V, (すべて選択 Ctrl+A), |, テキストを挿入 T, 画像を挿入 I, 表を挿入");
  });

  it("adds what only one kind of thing has", () => {
    const { canvas } = mount([
      createImage("i", "p", at(1)),
      createGroup("g", [shape("a", 3), shape("b", 4)]),
      shape("c", 6),
      shape("d", 8),
    ]);
    canvas.select(["i"]);
    expect(submenu(canvas, "image")).toBe("画像を差し替え, 切り抜き, 画像全体を表示, 枠いっぱいに表示");
    canvas.select(["g"]);
    expect(line(canvas.menu.items())).toContain("グループ解除 Ctrl+Shift+G");
    canvas.select(["c", "d"]);
    expect(submenu(canvas, "connect")).toBe("直線, 折れ線, 曲線");
    expect(canvas.menu.command("image")).toBeUndefined();
    expect(canvas.menu.command("toString")).toBeUndefined();
  });

  it("joins two shapes with a line of the kind that the person chose", () => {
    const { canvas } = mount([shape("c", 1), createShape("d", "rect", createFrame(6000000, 3000000, 900000, 900000))]);
    const joined = (id: string) => {
      canvas.select(["c", "d"]);
      canvas.menu.command(id)!.run!();
      const line = canvas.editor.deck.slides[0]!.elements.at(-1)!;
      canvas.undo();
      return line.type === "shape" && [connectorKind(line), line.connections?.start?.elementId, line.connections?.end?.elementId];
    };
    expect(joined("connect-straight")).toEqual(["straight", "c", "d"]);
    expect(joined("connect-elbow")).toEqual(["elbow", "c", "d"]);
    expect(joined("connect-curved")).toEqual(["curved", "c", "d"]);
  });

  it("writes the keys as a Mac does on a Mac", () => {
    vi.spyOn(navigator, "platform", "get").mockReturnValue("MacIntel");
    const { canvas } = mount([shape("a", 1)]);
    canvas.select(["a"]);
    const key = (id: string) => canvas.menu.command(id)!.shortcut;
    expect(["cut", "paste-format", "duplicate", "group"].map(key)).toEqual(["⌘X", "⇧⌘V", "⌘D", "⌘G"]);
  });
});

describe("groups by the keyboard", () => {
  it("makes a group and takes it apart", () => {
    const { canvas, root } = mount([shape("a", 1), shape("b", 3)]);
    canvas.select(["a", "b"]);
    const slide = root.querySelector(".pg-canvas")!;
    pressKey(slide, "g", { ctrlKey: true });
    expect(canvas.editor.deck.slides[0]!.elements.map(({ type }) => type)).toEqual(["group"]);
    pressKey(slide, "G", { ctrlKey: true, shiftKey: true });
    expect(canvas.editor.deck.slides[0]!.elements.map(({ id }) => id)).toEqual(["a", "b"]);
  });

  it("tells why one shape cannot be a group", () => {
    const { canvas, root } = mount([shape("a", 1)]);
    canvas.select(["a"]);
    pressKey(root.querySelector(".pg-canvas")!, "g", { ctrlKey: true });
    expect(root.querySelector(".pg-status")!.textContent).toMatch(/^「グループ化」ができませんでした/);
  });
});

describe("the opened menu", () => {
  it("passes over what cannot be used with the arrows, and tells why it cannot", () => {
    const { canvas, root } = mount([shape("a", 1)]);
    canvas.select(["a"]);
    pressKey(root.querySelector(".pg-canvas")!, "F10", { shiftKey: true });
    const name = () => document.activeElement!.firstChild!.textContent;
    const visited = [name()];
    for (let i = 0; i < 4; i++) {
      pressKey(document.activeElement!, "ArrowDown");
      visited.push(name());
    }
    expect(visited).toEqual(["切り取り", "コピー", "貼り付け", "書式をコピー", "複製"]);
    const button = [...menuOf(root)!.querySelectorAll("button")].find((node) => node.firstChild!.textContent === "書式を貼り付け")!;
    expect([button.disabled, button.title]).toEqual([true, "先に書式をコピーしてください"]);
  });

  it("keeps the text in editing and its selection, by the pointer and by the keyboard", () => {
    const { canvas, root } = mount([textBox()]);
    canvas.startEditing("t");
    canvas.text.setSelection(0, 2);
    const text = () => root.querySelector<HTMLElement>('[contenteditable="true"]')!;
    const open = [
      () => text().dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true })),
      () => pressKey(text(), "F10", { shiftKey: true }),
    ];
    for (const by of open) {
      by();
      expect(menuOf(root)!.querySelector("button")).toBe(document.activeElement);
      expect(canvas.state.mode.kind).toBe("text");
      pressKey(document.activeElement!, "Escape");
      expect(menuOf(root)).toBeNull();
      expect(document.activeElement).toBe(text());
      expect(canvas.text.targets()).toMatchObject([{ elementId: "t", from: 0, to: 2 }]);
    }
  });

  it("marks the choice that holds now", () => {
    const { canvas, root } = mount([shape("a", 1)]);
    canvas.select(["a"]);
    canvas.menu.open({ x: 0, y: 0 }, { first: [{ label: "なし", checked: false }, { label: "記号", checked: true }, null] });
    const marks = [...menuOf(root)!.querySelectorAll('[role="menuitemradio"]')].map((node) => node.getAttribute("aria-checked"));
    expect(marks).toEqual(["false", "true"]);
  });
});

describe("where a menu for the selection opens", () => {
  const size = { width: 240, height: 400 };
  const view = { innerWidth: 1280, innerHeight: 800 };
  const place = (x: number, y: number, width: number, height: number) => {
    const at = beside(new DOMRect(x, y, width, height), view);
    return typeof at === "function" ? at(size) : at;
  };
  it("opens on the side with room, and never on the selection where another side has room", () => {
    expect(place(100, 100, 200, 100)).toEqual({ left: 100, top: 208 });
    expect(place(100, 300, 200, 200)).toEqual({ left: 308, top: 300 });
    expect(place(900, 300, 200, 200)).toEqual({ left: 652, top: 300 });
    expect(place(100, 500, 1100, 200)).toEqual({ left: 100, top: 92 });
    // With no room on any side, the window decides how far down the menu goes.
    expect(place(0, 0, 1280, 800)).toEqual({ left: 0, top: 808 });
  });
});

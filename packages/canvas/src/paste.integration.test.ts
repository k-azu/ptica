// @vitest-environment happy-dom
// What a person pastes from another program or drops on the slide: what it becomes, and where it lands.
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
  Editor,
  type SlideElement,
} from "@ptica/core/engine";
import { clipboardText } from "@ptica/text-editor";
import { afterEach, describe, expect, it, vi } from "vitest";
import { SlideCanvas, type SlideCanvasOptions } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  Reflect.deleteProperty(navigator, "clipboard");
  vi.restoreAllMocks();
  document.body.replaceChildren();
});

const frame = createFrame(1000000, 1000000, 2000000, 1000000);

function mount(elements: SlideElement[] = [], options: Partial<SlideCanvasOptions> = {}) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), ...options });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  // The corner of the slide on the screen.
  vi.spyOn(slide, "getBoundingClientRect").mockReturnValue(new DOMRect(50, 20, 1000, 500));
  const elementsNow = () => canvas.editor.deck.slides[canvas.state.slideIndex]!.elements;
  return { canvas, root, slide, elements: elementsNow, last: () => elementsNow().at(-1)! };
}
type Mounted = ReturnType<typeof mount>;

const png = () => new File(["png"], "picture.png", { type: "image/png" });
const data = (types: Record<string, string>, files: File[] = []) => {
  const transfer = new DataTransfer();
  for (const [type, value] of Object.entries(types)) transfer.setData(type, value);
  for (const file of files) transfer.items.add(file);
  return transfer;
};
const paste = ({ slide }: Mounted, types: Record<string, string>, files?: File[]) =>
  slide.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data(types, files) }));
/** A drag of the browser. happy-dom leaves the data and the place out of the event. */
function drag(type: "dragover" | "drop", target: Element, types: Record<string, string>, files: File[] = [], at = { x: 50, y: 20 }) {
  const event = new DragEvent(type, { bubbles: true, cancelable: true });
  const dataTransfer = {
    types: [...Object.keys(types), ...(files.length ? ["Files"] : [])],
    files,
    getData: (type: string) => types[type] ?? "",
    dropEffect: "none",
  };
  Object.defineProperties(event, { dataTransfer: { value: dataTransfer }, clientX: { value: at.x }, clientY: { value: at.y } });
  target.dispatchEvent(event);
  return { taken: event.defaultPrevented, effect: dataTransfer.dropEffect };
}
/** Puts something on the clipboard of the system, as another program does, which the page can read. */
const systemClipboard = (types: Record<string, string>) => {
  const read = vi.fn(async () => [
    { types: Object.keys(types), getType: async (type: string) => new Blob([types[type]!], { type }) } as unknown as ClipboardItem,
  ]);
  Object.defineProperty(navigator, "clipboard", { value: { read }, configurable: true });
  return read;
};
const menuPaste = ({ canvas }: Mounted) => canvas.menu.command("paste")!.run!();
const words = (element: SlideElement) => (element.type === "shape" && element.text ? clipboardText(element.text.paragraphs) : undefined);
const cellWords = (element: SlideElement) =>
  element.type === "table" ? element.cells.map(({ row, column, text }) => `${row}${column}${clipboardText(text.paragraphs)}`) : [];
const status = ({ root }: Mounted) => root.querySelector(".pg-status")!.textContent;
const textBox = () => createTextBox("t", frame, createTextBody([createParagraph([createTextRun("あいう")])]));

describe("what a paste becomes", () => {
  it("makes a text box of text, and a table of the table of a web page or a spreadsheet", () => {
    const mounted = mount();
    paste(mounted, { "text/plain": "一行目\r\n二行目" });
    expect(words(mounted.last())).toBe("一行目\n二行目");
    // A spreadsheet adds a picture of the cells.
    paste(mounted, { "text/plain": "a\tb", "text/html": "<table><tr><td>a</td><td>b</td></tr></table>" }, [png()]);
    expect(cellWords(mounted.last())).toEqual(["00a", "01b"]);
  });

  it("fills the table from the selected cell, and adds the rows and the columns that lack", () => {
    const table = createTable("table", frame, 2, 2);
    const mounted = mount([table]);
    mounted.canvas.selectCells({ tableId: "table", anchor: table.cells[3]!.id, focus: table.cells[3]!.id });
    paste(mounted, { "text/plain": "x\ty\nz\tw" });
    const filled = mounted.last();
    if (filled.type !== "table") throw new Error("not a table");
    expect([filled.rows.length, filled.columns.length]).toEqual([3, 3]);
    expect(cellWords(filled).filter((cell) => cell.length > 2)).toEqual(["11x", "12y", "21z", "22w"]);
    expect(mounted.elements()).toHaveLength(1);
  });

  it("replaces the selected text while text is edited", () => {
    const mounted = mount([textBox()]);
    mounted.canvas.startEditing("t");
    mounted.canvas.text.setSelection(1, 2);
    paste(mounted, { "text/plain": "x" });
    expect([mounted.elements().length, words(mounted.last())]).toEqual([1, "あxう"]);
  });

  it("tells why it takes nothing from a clipboard with nothing for a slide", () => {
    const mounted = mount();
    paste(mounted, { "application/x-other": "data" });
    expect(status(mounted)).toBe("「貼り付け」ができませんでした。文字、表、画像のどれかをコピーしてから、もう一度試してください。");
    paste(mounted, {}, [new File(["notes"], "notes.pdf", { type: "application/pdf" })]);
    return vi.waitFor(() => expect(status(mounted)).toMatch(/^画像を入れられませんでした。PNG/));
  });

  it("moves a copy along on the same slide, further each time, and keeps its place on another slide", () => {
    const mounted = mount([createShape("a", "rect", frame)], { writeClipboard: async () => {} });
    const { canvas } = mounted;
    canvas.editStructure(() => [{ type: "insertSlide", index: 1, slide: createSlide("other") }], { label: "add" });
    canvas.selectSlide(0);
    canvas.select(["a"]);
    canvas.clipboard.copySelection();
    const text = canvas.clipboard.elementClipboard!;
    canvas.clipboard.pasteElements(text);
    canvas.clipboard.pasteElements(text);
    expect(mounted.elements().map((element) => element.frame.x - frame.x)).toEqual([0, 180000, 360000]);
    canvas.selectSlide(1);
    canvas.clipboard.pasteElements(text);
    expect(mounted.last().frame).toEqual(frame);
  });
});

describe("a paste from the menu", () => {
  it("takes what another program copied", async () => {
    const mounted = mount();
    systemClipboard({ "text/plain": "ほかのアプリ" });
    menuPaste(mounted);
    await vi.waitFor(() => expect(words(mounted.last())).toBe("ほかのアプリ"));
  });

  it("goes where the person edits text, also without its format", async () => {
    const mounted = mount([textBox()]);
    const bold = () => {
      const [element] = mounted.elements();
      return element!.type === "shape" && element!.text!.paragraphs[0]!.inlines.map(({ style }) => style.bold);
    };
    systemClipboard({ "text/plain": "太", "text/html": "<b>太</b>" });
    mounted.canvas.startEditing("t");
    mounted.canvas.text.setSelection(0, 3);
    menuPaste(mounted);
    await vi.waitFor(() => expect([words(mounted.last()), bold()]).toEqual(["太", [true]]));
    mounted.canvas.undo();
    mounted.canvas.startEditing("t");
    mounted.canvas.text.setSelection(0, 3);
    mounted.canvas.menu.command("paste-plain")!.run!();
    await vi.waitFor(() => expect([words(mounted.last()), bold()]).toEqual(["太", [false]]));
  });

  it("makes a new table of a copied range for the table tool, and says when none is copied", async () => {
    const table = createTable("table", frame, 2, 2);
    const mounted = mount([table]);
    const pasteTable = () => mounted.canvas.menu.command("paste-table")!.run!();
    const cell = table.cells[0]!.id;
    mounted.canvas.selectCells({ tableId: "table", anchor: cell, focus: cell });
    systemClipboard({ "text/plain": "a\tb", "text/html": "<table><tr><td>a</td><td>b</td></tr></table>" });
    pasteTable();
    await vi.waitFor(() => expect(mounted.elements()).toHaveLength(2));
    expect(cellWords(mounted.last())).toEqual(["00a", "01b"]);
    expect(mounted.elements()[0]).toEqual(table);
    systemClipboard({ "text/plain": "x" });
    pasteTable();
    await vi.waitFor(() => expect(status(mounted)).toMatch(/表計算で範囲をコピーしてから/));
    expect(mounted.elements()).toHaveLength(2);
  });

  it("asks for the key where the page may not read the clipboard", async () => {
    const mounted = mount();
    Object.defineProperty(navigator, "clipboard", {
      value: { read: () => Promise.reject(new DOMException("denied", "NotAllowedError")) },
      configurable: true,
    });
    menuPaste(mounted);
    await vi.waitFor(() =>
      expect(status(mounted)).toBe("「貼り付け」ができませんでした。Ctrl+V（Mac は ⌘+V）を押して貼り付けてください。"),
    );
  });

  it("changes nothing in a document that opened while the clipboard was read", async () => {
    const mounted = mount();
    let release = () => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    const read = systemClipboard({ "text/plain": "x" });
    read.mockImplementation(async () => {
      await held;
      return [{ types: ["text/plain"], getType: async () => new Blob(["x"]) } as unknown as ClipboardItem];
    });
    menuPaste(mounted);
    const next = createEmptyDeck();
    next.slides.push(createSlide("next"));
    mounted.canvas.setDocument(new Editor(next), {});
    release();
    await vi.waitFor(() => expect(status(mounted)).toMatch(/途中で文書が変わりました/));
    expect(mounted.elements()).toEqual([]);
  });
});

describe("a drop from another program", () => {
  it("puts text where the person drops it, and moves it back onto the slide at the edge", () => {
    const mounted = mount();
    mounted.canvas.view.setZoom(1);
    const scale = mounted.canvas.editor.deck.slideSize.cx / mounted.canvas.view.width;
    expect(drag("dragover", mounted.slide, { "text/plain": "" })).toEqual({ taken: true, effect: "copy" });
    drag("drop", mounted.slide, { "text/plain": "x" }, [], { x: 60, y: 30 });
    expect(mounted.last().frame).toMatchObject({ x: 10 * scale, y: 10 * scale });
    drag("drop", mounted.slide, { "text/plain": "x" }, [], { x: 100000, y: 30 });
    const { x, cx } = mounted.last().frame;
    expect(x + cx).toBe(mounted.canvas.editor.deck.slideSize.cx);
    // The same text at the same point again does not hide the one before.
    drag("drop", mounted.slide, { "text/plain": "x" }, [], { x: 60, y: 30 });
    expect(mounted.last().frame).toMatchObject({ x: 10 * scale + 180000, y: 10 * scale + 180000 });
  });

  it("puts text into the edited text", () => {
    const mounted = mount([textBox()]);
    mounted.canvas.startEditing("t");
    mounted.canvas.text.setSelection(3, 3);
    drag("drop", mounted.root.querySelector('[contenteditable="true"]')!, { "text/plain": "x" });
    expect([mounted.elements().length, words(mounted.last())]).toEqual([1, "あいうx"]);
  });

  it("leaves the slide as it was for what the editor itself drags, such as a part of the edited text", () => {
    const mounted = mount([textBox()]);
    mounted.canvas.startEditing("t");
    const text = mounted.root.querySelector('[contenteditable="true"]')!;
    const before = mounted.canvas.editor.deck;
    text.dispatchEvent(new DragEvent("dragstart", { bubbles: true }));
    expect(drag("dragover", text, { "text/plain": "" })).toEqual({ taken: true, effect: "none" });
    drag("drop", text, { "text/plain": "あ" });
    expect(mounted.canvas.editor.deck).toBe(before);
    text.dispatchEvent(new DragEvent("dragend", { bubbles: true }));
    expect(drag("dragover", text, { "text/plain": "" }).effect).toBe("copy");
  });

  it("does not take a drag with nothing for a slide", () => {
    const mounted = mount();
    expect(drag("dragover", mounted.slide, { "application/x-other": "data" }).taken).toBe(false);
  });
});

describe("a pasted format", () => {
  const fill = { kind: "solid", color: { kind: "rgb", value: "112233" } } as const;
  it("goes on everything that is selected", () => {
    const { canvas, elements } = mount([
      createShape("a", "rect", frame, { fill }),
      createShape("b", "rect", frame),
      createShape("c", "rect", frame),
    ]);
    canvas.select(["a"]);
    canvas.copyFormat();
    canvas.select(["b", "c"]);
    const before = canvas.editor.deck;
    expect(canvas.pasteFormat()).toBe(true);
    expect(elements().map((element) => element.type === "shape" && element.fill)).toEqual([fill, fill, fill]);
    canvas.undo();
    expect(canvas.editor.deck).toEqual(before);
  });

  it("goes on every selected cell", () => {
    const table = createTable("table", frame, 2, 2);
    const { canvas, last } = mount([createShape("a", "rect", frame, { fill }), table]);
    canvas.select(["a"]);
    canvas.copyFormat();
    canvas.selectCells({ tableId: "table", anchor: table.cells[0]!.id, focus: table.cells[1]!.id });
    canvas.pasteFormat();
    const pasted = last();
    expect(pasted.type === "table" && pasted.cells.map((cell) => JSON.stringify(cell.fill) === JSON.stringify(fill))).toEqual([
      true,
      true,
      false,
      false,
    ]);
  });
});

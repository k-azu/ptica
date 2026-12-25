// @vitest-environment happy-dom
// While a person edits text in the canvas, a host can change the same text through the editor, for example by applying
// a patch from another view or an accepted proposal. The caret must stay on the character it was on.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  getTextBody,
  resizeTableAxis,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

function mount() {
  const deck = createEmptyDeck();
  const box = (id: string, y: number, text: string) =>
    createTextBox(id, createFrame(0, y, 4000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));
  deck.slides.push(createSlide("s", [box("t", 0, "Hello world"), box("u", 2000000, "Other")]));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck) });
  canvases.push(canvas);
  canvas.startEditing("t");
  return canvas;
}

const plain = (canvas: SlideCanvas, id = "t") =>
  getTextBody(canvas.editor.deck, id)
    .paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))
    .join("\n");

/** Changes the text the way a host does: through the editor, not through the text being edited. */
function external(canvas: SlideCanvas, from: number, to: number, text: string, elementId = "t") {
  const result = canvas.editor.transact({
    operations: [{ type: "replaceText", elementId, from, to, paragraphs: [createParagraph(text ? [createTextRun(text)] : [])] }],
    origin: "external",
  });
  expect(result).toMatchObject({ ok: true });
}

function type(data: string) {
  const event = new InputEvent("beforeinput", { inputType: "insertText", data, bubbles: true, cancelable: true });
  document.querySelector('[contenteditable="true"]')!.dispatchEvent(event);
  expect(event.defaultPrevented).toBe(true);
}

/** The selection in the text being edited. */
function selection(canvas: SlideCanvas) {
  const mode = canvas.state.mode;
  if (mode.kind !== "text") throw new Error(`Text is not being edited: ${mode.kind}`);
  return mode.selection;
}

function key(init: KeyboardEventInit) {
  document.querySelector(".cx-text")!.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init }));
}

it("keeps the caret on its character when a change from elsewhere inserts text before it", () => {
  const canvas = mount();
  canvas.text.setSelection(6, 6); // Hello |world
  external(canvas, 0, 0, "Say: ");
  expect(selection(canvas)).toEqual({ anchor: 11, focus: 11 });
  type("big ");
  expect(plain(canvas)).toBe("Say: Hello big world");
  expect(selection(canvas)).toEqual({ anchor: 15, focus: 15 });
});

it("moves the caret and a selection with text removed or replaced around them", () => {
  const canvas = mount();
  // A selection keeps its characters and leaves out text inserted at either end of it.
  canvas.text.setSelection(6, 11); // Hello [world]
  external(canvas, 6, 6, ">");
  external(canvas, 12, 12, "<");
  expect(selection(canvas)).toEqual({ anchor: 7, focus: 12 });
  // A caret inside removed text moves to where the text was.
  canvas.text.setSelection(9, 9); // Hello >wo|rld<
  external(canvas, 5, 13, "");
  expect(selection(canvas)).toEqual({ anchor: 5, focus: 5 });
  type("!");
  expect(plain(canvas)).toBe("Hello!");
  // A caret inside replaced text keeps its offset into it, up to the length of the new text.
  canvas.text.setSelection(4, 4); // Hell|o!
  external(canvas, 0, 6, "Hi!");
  expect(selection(canvas)).toEqual({ anchor: 3, focus: 3 });
});

it("does not move the caret for changes to other text", () => {
  const canvas = mount();
  canvas.text.setSelection(6, 6);
  external(canvas, 0, 0, "More ", "u");
  expect(plain(canvas, "u")).toBe("More Other");
  expect(selection(canvas)).toEqual({ anchor: 6, focus: 6 });
});

it("keeps the caret where typing, undo and redo leave it", () => {
  const canvas = mount();
  type("!");
  type("?");
  expect(plain(canvas)).toBe("Hello world!?");
  expect(selection(canvas)).toEqual({ anchor: 13, focus: 13 });
  key({ key: "z", ctrlKey: true });
  expect(plain(canvas)).toBe("Hello world");
  expect(selection(canvas)).toEqual({ anchor: 11, focus: 11 });
  // After undoing a forward deletion, the caret stays where the deletion was.
  canvas.text.setSelection(5, 5);
  key({ key: "Delete" });
  key({ key: "Delete" });
  expect(plain(canvas)).toBe("Helloorld");
  key({ key: "z", ctrlKey: true });
  expect(plain(canvas)).toBe("Hello world");
  expect(selection(canvas)).toEqual({ anchor: 5, focus: 5 });
  key({ key: "z", ctrlKey: true, shiftKey: true });
  expect(plain(canvas)).toBe("Helloorld");
  expect(selection(canvas)).toEqual({ anchor: 5, focus: 5 });
});

it("keeps the caret out of an emoji that a change from elsewhere puts around it, so the next character goes in once", () => {
  const canvas = mount();
  canvas.text.setSelection(1, 1);
  const result = canvas.editor.transact({
    operations: [
      { type: "replaceText", elementId: "t", from: 0, to: 0, paragraphs: [createParagraph([createTextRun("X")])] },
      { type: "replaceText", elementId: "t", from: 1, to: 3, paragraphs: [createParagraph([createTextRun("😀")])] },
    ],
    origin: "external",
  });
  expect(result).toMatchObject({ ok: true });
  expect(plain(canvas)).toBe("X😀llo world");
  expect(selection(canvas)).toEqual({ anchor: 3, focus: 3 });
  const version = canvas.editor.version;
  type("Z");
  expect(plain(canvas)).toBe("X😀Zllo world");
  expect(canvas.editor.version).toBe(version + 1);
});

/** A control beside the canvas that has the focus, as a field of a panel. */
function focusedControl() {
  const button = document.body.appendChild(document.createElement("button"));
  button.focus();
  return button;
}
const edited = () => document.querySelector('.cx-text[contenteditable="true"]');

it.each([
  ["at a caret", "Hello", 2, 2],
  ["in an empty text", "", 0, 0],
  ["for a selection", "Hello", 1, 3],
])("leaves the focus on a control of the host that formats the text %s", (_, text, anchor, focus) => {
  const canvas = mount();
  external(canvas, 0, 11, text);
  canvas.text.setSelection(anchor, focus);
  const control = focusedControl();
  canvas.text.format({ bold: true });
  expect(document.activeElement).toBe(control);
  expect(canvas.text.currentFormat()?.style.bold).toBe(true);
  // The control gives the focus back, and the selection is still there.
  canvas.text.focus();
  expect(document.activeElement).toBe(edited());
  expect(selection(canvas)).toEqual({ anchor, focus });
});

it("leaves the focus on a control of the host when a change draws the text again", () => {
  const canvas = mount();
  const control = focusedControl();
  external(canvas, 0, 0, "Say: ");
  expect(document.activeElement).toBe(control);
  canvas.setDocument(new Editor(canvas.editor.deck), {}, { preserveView: true });
  expect(canvas.state.mode.kind).toBe("text");
  expect(document.activeElement).toBe(control);
});

it("keeps the focus in the text when a change draws it again", () => {
  const canvas = mount();
  external(canvas, 0, 0, "Say: ");
  expect(document.activeElement).toBe(edited());
  const before = edited();
  canvas.setDocument(new Editor(canvas.editor.deck), {}, { preserveView: true });
  expect(edited()).not.toBe(before);
  expect(document.activeElement).toBe(edited());
  // The menu had the focus, and closes with the change.
  canvas.menu.open({ x: 0, y: 0 });
  expect(document.activeElement?.getAttribute("role")).toBe("menuitem");
  external(canvas, 0, 0, "I ");
  expect(document.activeElement).toBe(edited());
});

it("gives the focus to the text for a host that focuses the canvas or sets the selection", () => {
  const canvas = mount();
  focusedControl();
  canvas.focus();
  expect(document.activeElement).toBe(edited());
  focusedControl();
  canvas.text.setSelection(1, 2);
  expect(document.activeElement).toBe(edited());
  focusedControl();
  canvas.startEditing("u");
  expect(document.activeElement).toBe(edited());
  canvas.exitMode("text");
  canvas.focus();
  expect(document.activeElement).toBe(document.querySelector(".pg-canvas"));
});

it("goes on with the text, at the same caret, through a zoom, a wider window and a change of the table around it", () => {
  const canvas = mount();
  canvas.text.setSelection(2, 5);
  for (const change of [
    () => canvas.view.setZoom(2),
    () => canvas.view.setZoom("fit"),
    () => canvas.view.setInsets({ bottom: 40 }),
    () => external(canvas, 0, 0, "Another: ", "u"),
  ]) {
    change();
    expect(selection(canvas)).toEqual({ anchor: 2, focus: 5 });
    expect(document.activeElement).toBe(edited());
  }

  const table = createTable("table", createFrame(0, 4000000, 4000000, 1000000), 2, 2);
  expect(
    canvas.editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 2, element: table }] }),
  ).toMatchObject({ ok: true });
  const [cell] = table.cells;
  canvas.startEditing("table", { cellId: cell!.id });
  type("abc");
  canvas.tables.setBorders("table", "all", { kind: "none" });
  canvas.tables.setCellStyle("table", { fill: { kind: "none" } });
  canvas.editStructure(() => resizeTableAxis(canvas.editor.deck, "table", "row", 0, 900000), { label: "行の高さ" });
  expect(canvas.state.mode).toMatchObject({ kind: "text", elementId: "table", cellId: cell!.id, selection: { anchor: 3, focus: 3 } });
});

describe("searching while text is edited", () => {
  const panel = () => document.querySelector<HTMLElement>(".pg-find")!;
  const query = () => panel().querySelector<HTMLInputElement>('input[aria-label="検索する文字"]')!;

  it("goes on with the text after the search box closes, at the caret from before or with the found words selected", () => {
    const canvas = mount();
    canvas.text.setSelection(6, 6);
    canvas.find.open();
    expect([canvas.state.mode.kind, document.activeElement]).toEqual(["text", query()]);
    canvas.find.close();
    expect(document.activeElement).toBe(edited());
    expect(selection(canvas)).toEqual({ anchor: 6, focus: 6 });
    // The search starts at the caret.
    canvas.find.open();
    canvas.find.search("o", {});
    canvas.find.close();
    expect(selection(canvas)).toEqual({ anchor: 7, focus: 8 });
    type("O");
    expect(plain(canvas)).toBe("Hello wOrld");
  });

  it("searches for the selected words from where they are", () => {
    const canvas = mount();
    external(canvas, 0, 0, "world ");
    canvas.text.setSelection(12, 17);
    canvas.find.open();
    expect(query().value).toBe("world");
    expect(panel().querySelector(".pg-find-count")!.textContent).toBe("2 / 2");
    expect(selection(canvas)).toEqual({ anchor: 12, focus: 17 });
  });

  it("replaces words in the text without ending the editing, and leaves it for a match elsewhere", () => {
    const canvas = mount();
    canvas.text.setSelection(11, 11);
    canvas.find.open(true);
    canvas.find.search("ello", {});
    canvas.find.replaceCurrent("i");
    expect(plain(canvas)).toBe("Hi world");
    expect(selection(canvas)).toEqual({ anchor: 8, focus: 8 });
    canvas.find.search("Other", {});
    expect(canvas.state).toMatchObject({ mode: { kind: "select" }, selection: ["u"] });
  });
});

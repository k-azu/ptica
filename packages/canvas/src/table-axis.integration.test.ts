// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  Editor,
  locateElement,
  mergeTableCells,
  type TableElement,
  tableCellAt,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas } from "./slide-canvas.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

function mount(rows: number, columns: number) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(2000000, 2000000, 4000000, 2000000), rows, columns)]));
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  const table = () => locateElement(editor.deck, "t")!.element as TableElement;
  const at = (row: number, column: number) => tableCellAt(table(), row, column)!;
  return {
    editor,
    canvas,
    table,
    at,
    size: () => [table().rows.length, table().columns.length],
    select: (from: [number, number], to = from) => canvas.selectCells({ tableId: "t", anchor: at(...from).id, focus: at(...to).id }),
    command: (id: string) => canvas.tables.axisCommands().find((command) => command.id === id)!,
    tab: (shiftKey = false) => {
      const target = root.querySelector('[contenteditable="true"]') ?? root.querySelector(".pg-canvas")!;
      target.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", shiftKey, bubbles: true, cancelable: true }));
    },
  };
}

it("adds and deletes as many rows and columns as are selected, and names how many", () => {
  const { canvas, editor, at, size, select, command } = mount(4, 3);
  expect(canvas.tables.axisCommands()).toEqual([]);
  select([1, 0]);
  expect(canvas.tables.axisCommands().map(({ label }) => label)).toEqual([
    "行を上に追加",
    "行を下に追加",
    "行を削除",
    "列を左に追加",
    "列を右に追加",
    "列を削除",
  ]);
  const cell = at(1, 0).id;
  const before = editor.deck;
  select([1, 0], [2, 1]);
  expect(canvas.tables.axisCommands().map(({ label }) => label)).toEqual([
    "2行を上に追加",
    "2行を下に追加",
    "2行を削除",
    "2列を左に追加",
    "2列を右に追加",
    "2列を削除",
  ]);
  command("row-before").run!();
  expect([size(), at(3, 0).id]).toEqual([[6, 3], cell]);
  canvas.undo();
  expect(editor.deck).toEqual(before);
  command("column-after").run!();
  expect([size(), at(1, 0).id]).toEqual([[4, 5], cell]);
  canvas.undo();
  command("delete-row").run!();
  expect(size()).toEqual([2, 3]);
  canvas.undo();
  select([1, 0], [2, 1]);
  command("delete-column").run!();
  expect(size()).toEqual([4, 1]);
});

it("counts the rows of a merged cell that reaches out of the selected ones", () => {
  const { canvas, editor, at, size, select, command } = mount(5, 2);
  canvas.execute(mergeTableCells(editor.deck, "t", { row: 1, column: 1, rowSpan: 3, columnSpan: 1 }), "結合");
  select([0, 0], [1, 1]);
  expect(command("delete-row").label).toBe("4行を削除");
  command("delete-row").run!();
  expect(size()).toEqual([1, 2]);
  canvas.undo();
  // A row inside it is one row.
  select([2, 0]);
  expect(command("delete-row").label).toBe("行を削除");
  command("delete-row").run!();
  expect([size(), at(1, 1).rowSpan]).toEqual([[4, 2], 2]);
});

it("tells why rows cannot be added or deleted", () => {
  const { select, command } = mount(99, 1);
  select([0, 0], [1, 0]);
  expect(command("row-before")).toMatchObject({ disabled: true, reason: "行は100行までです" });
  expect(command("delete-row").disabled).toBeUndefined();
  expect(command("delete-column")).toMatchObject({ disabled: true, reason: "すべての列は削除できません" });
});

it("goes to the next cell with Tab, and from the last one to a new row that one undo removes", () => {
  const { canvas, editor, at, size, tab } = mount(2, 2);
  canvas.startEditing("t", { cellId: at(1, 0).id });
  tab();
  expect(canvas.state.mode).toMatchObject({ kind: "text", cellId: at(1, 1).id });
  const before = editor.deck;
  tab();
  expect(size()).toEqual([3, 2]);
  expect(canvas.state.mode).toMatchObject({ kind: "text", cellId: at(2, 0).id });
  tab(true);
  expect(canvas.state.mode).toMatchObject({ kind: "text", cellId: at(1, 1).id });
  canvas.undo();
  expect(editor.deck).toEqual(before);
  expect(canvas.state.mode).toMatchObject({ kind: "text", cellId: at(1, 1).id });
});

it("stays in the last cell where the table can take no more rows", () => {
  const { canvas, at, size, tab } = mount(100, 1);
  canvas.startEditing("t", { cellId: at(99, 0).id });
  tab();
  expect(size()).toEqual([100, 1]);
  expect(canvas.state.cells?.focus).toBe(at(99, 0).id);
  expect(document.querySelector(".pg-status")!.textContent).toContain("表は 100 行 100 列までです");
});

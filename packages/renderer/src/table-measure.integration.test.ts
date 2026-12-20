// A table row grows to fit the text of its cells, so the height measured for a cell follows its text. Heights are
// remembered only for text that cannot change: text frozen only at the top can still change inside.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  Editor,
  type TableElement,
} from "@ptica/core/app-api";
import { measureTableCellHeights } from "@ptica/renderer/engine";
import { Window } from "happy-dom";
import { expect, it } from "vitest";

/** A page that lays out nothing, where a box is 10 px high for each character in it. */
function page() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const context = { font: "", fontKerning: "auto", measureText: (text: string) => ({ width: 10 * [...text].length }) };
  Object.defineProperty(win.HTMLCanvasElement.prototype, "getContext", { value: () => context, configurable: true });
  const layout = { reads: 0 };
  Object.defineProperty(win.HTMLElement.prototype, "getBoundingClientRect", {
    value(this: HTMLElement) {
      layout.reads++;
      const height = 10 * (this.textContent ?? "").length;
      return { x: 0, y: 0, top: 0, left: 0, right: 0, bottom: height, width: 0, height };
    },
    configurable: true,
  });
  return { doc, layout };
}

function frozenTable() {
  const source = createEmptyDeck();
  const table = createTable("t", createFrame(0, 0, 3000000, 1000000), 1, 1);
  table.cells[0]!.text = createTextBody([createParagraph([createTextRun("ab")])]);
  source.slides.push(createSlide("s", [table]));
  const { deck } = new Editor(source);
  return { deck, table: deck.slides[0]!.elements[0] as TableElement };
}

it("measures the text of a document that cannot change once", () => {
  const { doc, layout } = page();
  const { deck, table } = frozenTable();
  const first = measureTableCellHeights(deck, table, { document: doc });
  const reads = layout.reads;
  expect(reads).toBeGreaterThan(0);
  expect(measureTableCellHeights(deck, table, { document: doc })).toEqual(first);
  expect(layout.reads).toBe(reads);
});

it("measures a cell again after its text changes inside a value frozen only at the top", () => {
  const { doc } = page();
  const { deck, table } = frozenTable();
  const cell = table.cells[0]!;
  const run = { ...createTextRun("ab") };
  const text = Object.freeze({ ...cell.text, paragraphs: [{ ...cell.text.paragraphs[0]!, inlines: [run] }] });
  const shallow: TableElement = { ...table, cells: [{ ...cell, text }] };
  const before = measureTableCellHeights(deck, shallow, { document: doc })[cell.id]!;
  run.text = "abcdefgh";
  expect(measureTableCellHeights(deck, shallow, { document: doc })[cell.id]).toBeGreaterThan(before);
});

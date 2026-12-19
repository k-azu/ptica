// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  Editor,
  mergeTableCells,
  type TableElement,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createHandles } from "./handles.ts";

it("shows the move handle only on an empty ordinary text box, and turns and flips the handles with the frame", async () => {
  const { createTextBox, createTextBody, createParagraph, createTextRun } = await import("@ptica/extension-office/model");
  const frame = { ...createFrame(0, 0, 3000, 2000), rot: 5400000, flipH: true };
  const empty = createTextBox("t", frame, createTextBody([createParagraph([])]));
  const host = createHandles(document, empty, { scale: 10, zoom: 0.5 });
  expect(host.style.transform).toBe("rotate(90deg) scale(-1, 1)");
  expect(host.querySelector('[data-element-move="t"]')).not.toBeNull();
  expect(host.querySelector('[data-handle="rotate"]')).not.toBeNull();
  for (const element of [
    { ...empty, placeholder: { kind: "body" as const } },
    { ...empty, textBox: false },
    { ...empty, text: createTextBody([createParagraph([createTextRun(" ")])]) },
    { ...empty, text: createTextBody([createParagraph([]), createParagraph([])]) },
  ])
    expect(createHandles(document, element, { scale: 10 }).querySelector("[data-element-move]")).toBeNull();
});

it("resizes a single cell table at its right and bottom edges, apart from the outer move area", () => {
  const table = createTable("t", createFrame(0, 0, 3000, 2000), 1, 1);
  const host = createHandles(document, table, { scale: 10 });
  expect(host.querySelectorAll('[data-handle^="table:"]')).toHaveLength(8);
  expect(host.querySelectorAll("[data-table-border]")).toHaveLength(2);
  expect(
    host.querySelector('[data-handle^="column:"]:not([data-table-border]), [data-handle^="row:"]:not([data-table-border])'),
  ).toBeNull();
  for (const [axis, edge, position, size] of [
    ["column", "右", "left", "width"],
    ["row", "下", "top", "height"],
  ] as const) {
    const resize = host.querySelector<HTMLElement>(`[data-table-border="${axis}:0"]`)!;
    const move = host.querySelector<HTMLElement>(`[data-table-edge="${edge}"]`)!;
    expect(Number.parseFloat(resize.style[position]) + Number.parseFloat(resize.style[size])).toBe(Number.parseFloat(move.style[position]));
  }
});

it("lets cell boundaries without borders be dragged, and puts no area inside merged cells", () => {
  const table = createTable("t", createFrame(0, 0, 3000, 2000), 2, 3);
  for (const cell of table.cells)
    cell.borders = { left: { kind: "none" }, right: { kind: "none" }, top: { kind: "none" }, bottom: { kind: "none" } };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [table]));
  const editor = new Editor(deck);
  expect(createHandles(document, table, { scale: 10 }).querySelectorAll("[data-table-border]")).toHaveLength(5);
  editor.transact({ operations: mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }) });
  const host = createHandles(document, editor.deck.slides[0]!.elements[0] as TableElement, { scale: 10 });
  expect(host.querySelector('[data-table-border="column:0"]')).toBeNull();
  expect(host.querySelector('[data-table-border="column:1"]')).not.toBeNull();
  const row = host.querySelector<HTMLElement>('[data-table-border="row:0"]')!;
  expect(Number.parseFloat(row.style.left)).toBeGreaterThanOrEqual(200);
  expect(host.querySelector('[data-table-border="column:2"]')).not.toBeNull();
  expect(host.querySelector('[data-table-border="row:1"]')).not.toBeNull();
});

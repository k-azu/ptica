import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  type Deck,
  Editor,
  locateElement,
  mergeTableCells,
  type Operation,
  setTableBorders,
  type TableBorder,
  type TableBorderTarget,
  type TableElement,
  type TableRange,
  tableBorderSides,
  wholeTableRange,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const frame = createFrame(0, 0, 3000000, 1500000);
function deckOf(table: TableElement): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [table]));
  return deck;
}
function applied(deck: Deck, operations: Operation[]): Deck {
  const editor = new Editor(deck);
  const result = editor.transact({ operations });
  if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
  return editor.deck;
}
const tableOf = (deck: Deck) => locateElement(deck, "t")!.element as TableElement;
/** Sides as "r0c1.top", without the table prefix, sorted. */
const sides = (table: TableElement, range: TableRange, target: TableBorderTarget) =>
  tableBorderSides(table, range, target)
    .map(({ cellId, side }) => `${cellId.replace("t.", "")}.${side}`)
    .sort();
const border = (table: TableElement, cell: string, side: keyof TableElement["cells"][number]["borders"]): TableBorder =>
  table.cells.find((c) => c.id === `t.${cell}`)!.borders[side];

const topLeft: TableRange = { row: 0, column: 0, rowSpan: 2, columnSpan: 2 };
const NONE: TableBorder = { kind: "none" };
const thick: TableBorder = { kind: "solid", color: { kind: "rgb", value: "FF0000" }, width: 38100, dash: "dash" };

it("finds the sides on each edge group, including the facing sides of cells next to the range", () => {
  const table = createTable("t", frame, 3, 3);
  const expected = {
    top: ["r0c0.top", "r0c1.top"],
    bottom: ["r1c0.bottom", "r1c1.bottom", "r2c0.top", "r2c1.top"],
    left: ["r0c0.left", "r1c0.left"],
    right: ["r0c1.right", "r0c2.left", "r1c1.right", "r1c2.left"],
    insideHorizontal: ["r0c0.bottom", "r0c1.bottom", "r1c0.top", "r1c1.top"],
    insideVertical: ["r0c0.right", "r0c1.left", "r1c0.right", "r1c1.left"],
  };
  for (const [target, list] of Object.entries(expected)) expect(sides(table, topLeft, target as TableBorderTarget), target).toEqual(list);
  const union = (...targets: (keyof typeof expected)[]) => targets.flatMap((target) => expected[target]).sort();
  expect(sides(table, topLeft, "outside")).toEqual(union("top", "bottom", "left", "right"));
  expect(sides(table, topLeft, "inside")).toEqual(union("insideHorizontal", "insideVertical"));
  expect(sides(table, topLeft, "all")).toEqual(union("top", "bottom", "left", "right", "insideHorizontal", "insideVertical"));
  // The edges of the whole table have no neighbors.
  expect(sides(table, wholeTableRange(table), "top")).toEqual(["r0c0.top", "r0c1.top", "r0c2.top"]);
});

it("includes a merged neighbor that extends past the range and rejects a range that cuts a merged cell", () => {
  const deck = deckOf(createTable("t", frame, 3, 3));
  const merged = applied(deck, mergeTableCells(deck, "t", { row: 2, column: 0, rowSpan: 1, columnSpan: 3 }));
  const table = tableOf(merged);
  // The merged cell's top runs under all three columns, and it is the only side across from the range's bottom edge.
  expect(sides(table, topLeft, "bottom")).toEqual(["r1c0.bottom", "r1c1.bottom", "r2c0.top"]);
  // Removing that edge leaves no line on it. Past the range, r1c2 keeps its own bottom line.
  const cleared = tableOf(applied(merged, setTableBorders(merged, "t", topLeft, "bottom", NONE)));
  for (const name of ["r1c0.bottom", "r1c1.bottom", "r2c0.top"]) {
    const [cell, side] = name.split(".") as [string, "top"];
    expect(border(cleared, cell, side), name).toEqual(NONE);
  }
  expect(border(cleared, "r1c2", "bottom")).toMatchObject({ kind: "solid" });
  // Inside the merged cell there is no edge.
  expect(sides(table, { row: 2, column: 0, rowSpan: 1, columnSpan: 3 }, "insideVertical")).toEqual([]);
  expect(() => tableBorderSides(table, { row: 2, column: 0, rowSpan: 1, columnSpan: 2 }, "all")).toThrow(
    "A border range cannot cover part of a merged cell.",
  );
  expect(() => tableBorderSides(table, { row: 0, column: 2, rowSpan: 1, columnSpan: 2 }, "all")).toThrow("Border range outside the table.");
  for (const range of [
    { row: 0, column: 0, rowSpan: 0, columnSpan: 1 },
    { row: 0, column: 0.5, rowSpan: 1, columnSpan: 1 },
  ])
    expect(() => tableBorderSides(table, range, "all"), JSON.stringify(range)).toThrow(
      "A border range needs integer positions and spans of at least 1.",
    );
});

it("sets both sides of each chosen edge to the border and keeps every other side", () => {
  const deck = deckOf(createTable("t", frame, 3, 3));
  const before = tableOf(deck);
  const editor = new Editor(deck);
  const run = (target: TableBorderTarget, value: TableBorder) => {
    const operations = setTableBorders(editor.deck, "t", topLeft, target, value);
    if (operations.length) expect(editor.transact({ operations }).ok).toBe(true);
    return operations;
  };
  run("outside", thick);
  let table = tableOf(editor.deck);
  for (const name of sides(table, topLeft, "outside")) {
    const [cell, side] = name.split(".") as [string, "top"];
    expect(border(table, cell, side), name).toEqual(thick);
  }
  expect(border(table, "r0c0", "bottom")).toEqual(border(before, "r0c0", "bottom"));
  expect(table.cells.find((c) => c.id === "t.r2c2")).toEqual(before.cells.find((c) => c.id === "t.r2c2"));
  // A second identical change has nothing to do.
  expect(run("outside", thick)).toEqual([]);

  run("inside", NONE);
  table = tableOf(editor.deck);
  expect([border(table, "r0c0", "right"), border(table, "r0c1", "left"), border(table, "r1c0", "top")]).toEqual([NONE, NONE, NONE]);
  expect(border(table, "r0c0", "top")).toEqual(thick);

  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(deck);
});

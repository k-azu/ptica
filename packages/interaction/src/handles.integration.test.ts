// @vitest-environment happy-dom

import { moveShapeAdjustment } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  mergeTableCells,
  shapeAdjustmentHandles,
  type TableElement,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { formatHandle, parseHandle } from "./handle-id.ts";
import { createHandles, type HandleLabels } from "./handles.ts";
import { MARKS } from "./marks.ts";

const labels: HandleLabels = {
  handle: (handle) => `Drag ${formatHandle(handle)}`,
  adjustment: (index, vertex) => `${vertex ? "Point" : "Adjustment"} ${index + 1}`,
  connectorAdjustment: "Drag to move the segment",
  connectorSegment: "Drag to add a detour",
  tableBorder: (axis, index) => ({ name: `Border after ${axis} ${index + 1}`, title: `Drag to resize ${axis} ${index + 1}` }),
  moveTable: "Drag the edge to move the table",
  moveTextBox: "Move the text box",
};

it("shows the move handle only on an empty ordinary text box, and turns and flips the handles with the frame", () => {
  const frame = { ...createFrame(0, 0, 3000, 2000), rot: 5400000, flipH: true };
  const empty = createTextBox("t", frame, createTextBody([createParagraph([])]));
  const host = createHandles(document, empty, { labels, scale: 10, zoom: 0.5 });
  expect(host.style.transform).toBe("rotate(90deg) scale(-1, 1)");
  expect(host.querySelector('[data-element-move="t"]')).not.toBeNull();
  expect(host.querySelector('[data-handle="rotate"]')).not.toBeNull();
  for (const element of [
    { ...empty, placeholder: { kind: "body" as const } },
    { ...empty, textBox: false },
    { ...empty, text: createTextBody([createParagraph([createTextRun(" ")])]) },
    { ...empty, text: createTextBody([createParagraph([]), createParagraph([])]) },
  ])
    expect(createHandles(document, element, { labels, scale: 10 }).querySelector("[data-element-move]")).toBeNull();
});

it("resizes a single cell table at its right and bottom edges, apart from the outer move area", () => {
  const table = createTable("t", createFrame(0, 0, 3000, 2000), 1, 1);
  const host = createHandles(document, table, { labels, scale: 10 });
  expect(host.querySelectorAll('[data-handle^="table:"]')).toHaveLength(8);
  expect(host.querySelectorAll("[data-table-border]")).toHaveLength(2);
  expect(
    host.querySelector('[data-handle^="column:"]:not([data-table-border]), [data-handle^="row:"]:not([data-table-border])'),
  ).toBeNull();
  for (const [axis, edge, position, size] of [
    ["column", "right", "left", "width"],
    ["row", "bottom", "top", "height"],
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
  expect(createHandles(document, table, { labels, scale: 10 }).querySelectorAll("[data-table-border]")).toHaveLength(5);
  editor.transact({ operations: mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }) });
  const host = createHandles(document, editor.deck.slides[0]!.elements[0] as TableElement, { labels, scale: 10 });
  expect(host.querySelector('[data-table-border="column:0"]')).toBeNull();
  expect(host.querySelector('[data-table-border="column:1"]')).not.toBeNull();
  const row = host.querySelector<HTMLElement>('[data-table-border="row:0"]')!;
  expect(Number.parseFloat(row.style.left)).toBeGreaterThanOrEqual(200);
  expect(host.querySelector('[data-table-border="column:2"]')).not.toBeNull();
  expect(host.querySelector('[data-table-border="row:1"]')).not.toBeNull();
});

it("names every handle it draws in the form that parseHandle reads", () => {
  const frame = createFrame(0, 0, 3000, 2000);
  const adjustments = { handles: shapeAdjustmentHandles, move: moveShapeAdjustment };
  const hosts = [
    createHandles(document, createShape("s", "roundRect", frame), { labels, scale: 10, adjustments }),
    createHandles(document, createShape("c", "bentConnector3", frame), { labels, scale: 10, adjustments }),
    createHandles(document, createLine("l", { x: 0, y: 0 }, { x: 3000, y: 2000 }), { labels, scale: 10 }),
    createHandles(document, createTable("t", frame, 2, 2), { labels, scale: 10 }),
    createHandles(document, createImage("i", "a", frame), { labels, scale: 10 }),
    createHandles(document, createImage("i", "a", frame), { labels, scale: 10, mode: "crop" }),
    createHandles(document, createGroup("g", [createShape("child", "rect", frame)]), { labels, scale: 10 }),
  ];
  const names = hosts.flatMap((host) => [...host.querySelectorAll<HTMLElement>("[data-handle]")].map((node) => node.dataset.handle!));
  for (const name of names) expect(formatHandle(parseHandle(name)!)).toBe(name);
  expect(new Set(names.map((name) => parseHandle(name)!.kind))).toEqual(
    new Set(["shape", "rotate", "adjust", "segment", "line", "table", "row", "column", "image", "pan", "crop", "group"]),
  );
});

it("takes the names and tooltips of the handles from its labels", () => {
  const adjustments = { handles: shapeAdjustmentHandles, move: moveShapeAdjustment };
  const label = (host: HTMLElement, selector: string) => {
    const node = host.querySelector<HTMLElement>(selector)!;
    return [node.getAttribute("aria-label"), node.title];
  };
  const box = createHandles(document, createShape("s", "roundRect", createFrame(0, 0, 3000, 2000)), { labels, scale: 10, adjustments });
  expect(label(box, '[data-handle="shape:nw"]')).toEqual(["Drag shape:nw", "Drag shape:nw"]);
  expect(label(box, '[data-handle="rotate"]')).toEqual(["Drag rotate", "Drag rotate"]);
  expect(label(box, '[data-handle="adjust:0"]')).toEqual(["Adjustment 1", "Adjustment 1"]);
  const elbow = createHandles(document, createShape("c", "bentConnector3", createFrame(0, 0, 3000, 2000)), {
    labels,
    scale: 10,
    adjustments,
  });
  expect(label(elbow, '[data-handle="adjust:0"]')).toEqual(["Adjustment 1", "Drag to move the segment"]);
  expect(label(elbow, '[data-handle="segment:0"]')).toEqual(["Drag to add a detour", "Drag to add a detour"]);
  const table = createHandles(document, createTable("t", createFrame(0, 0, 3000, 2000), 2, 2), { labels, scale: 10 });
  expect(label(table, '[data-table-border="column:0"]')).toEqual(["Border after column 1", "Drag to resize column 1"]);
  expect(table.querySelector<HTMLElement>("[data-table-move]")!.title).toBe("Drag the edge to move the table");
  const empty = createTextBox("b", createFrame(0, 0, 3000, 2000), createTextBody([createParagraph([])]));
  expect(label(createHandles(document, empty, { labels, scale: 10 }), "[data-element-move]")).toEqual([
    "Move the text box",
    "Move the text box",
  ]);
});

it("gives every handle a halo, and fills the handles that crop and the end of a line that is connected", () => {
  const frame = createFrame(0, 0, 3000, 2000);
  const handles = (element: Parameters<typeof createHandles>[1], mode: "normal" | "crop" = "normal") => [
    ...createHandles(document, element, {
      labels,
      scale: 10,
      mode,
      adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
    }).querySelectorAll<HTMLElement>("[data-handle]:not([data-table-border])"),
  ];
  const image = createImage("i", "asset", frame);
  const line = {
    ...createLine("l", { x: 0, y: 0 }, { x: 3000, y: 2000 }),
    connections: { end: { elementId: "s", side: "left" as const } },
  };
  const all = [handles(createShape("s", "roundRect", frame)), handles(image), handles(image, "crop"), handles(line)].flat();
  expect(all.length).toBeGreaterThan(15);
  for (const handle of all) expect(handle.style.boxShadow, handle.dataset.handle).toContain(MARKS.halo);
  const filled = (nodes: HTMLElement[]) =>
    nodes.filter((node) => node.style.background === MARKS.accent).map((node) => node.dataset.handle);
  expect(filled(handles(image))).toEqual([]);
  expect(filled(handles(image, "crop"))).toHaveLength(5);
  expect(filled(handles(line))).toEqual([formatHandle({ kind: "line", end: "end" })]);
});

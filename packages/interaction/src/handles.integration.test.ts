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
import { createHandles, fitHandles, fittingDirections, type HandleLabels } from "./handles.ts";
import { MARKS } from "./marks.ts";

const labels: HandleLabels = {
  handle: (handle) => `Drag ${formatHandle(handle)}`,
  adjustment: (index) => `Adjustment ${index + 1}`,
  point: (kind, number) => ({ name: `${kind} ${number}`, title: `Drag ${kind} ${number}` }),
  connectorAdjustment: (curved) => (curved ? "Drag to bend" : "Drag to move the segment"),
  connectorSegment: "Drag to add a detour",
  tableBorder: (axis, index) => ({ name: `Border after ${axis} ${index + 1}`, title: `Drag to resize ${axis} ${index + 1}` }),
  moveTable: "Drag the edge to move the table",
  moveTextBox: "Move the text box",
};

/** A CSS length of a handle in slide pixels, at a zoom. */
function pixels(length: string, zoom = 1): number {
  const expression = length
    .replaceAll("var(--cx-handle-unit)", String(1 / zoom))
    .replace(/(\d)px/g, "$1")
    .replaceAll("calc(", "(")
    .replace(/clamp\(/g, "clamp(")
    .replace(/\b(min|max)\(/g, "Math.$1(");
  return new Function("clamp", `return ${expression};`)((low: number, value: number, high: number) =>
    Math.max(low, Math.min(value, high)),
  ) as number;
}
/** What a press can hit and what shows, on the screen, from the top left of the frame. */
function areas(host: HTMLElement, zoom: number) {
  return new Map(
    [...host.querySelectorAll<HTMLElement>("[data-handle]:not([data-table-border])")]
      .filter((node) => !node.hidden)
      .map((node) => {
        const mark = node.querySelector<HTMLElement>(".cx-mark")!;
        const [left, top, width, height] = (["left", "top", "width", "height"] as const).map((key) => pixels(node.style[key], zoom) * zoom);
        const size = pixels(mark.style.width, zoom) * zoom;
        const x = left! + pixels(mark.style.left, zoom) * zoom + size / 2,
          y = top! + pixels(mark.style.top, zoom) * zoom + size / 2;
        const round = (n: number) => Math.round(n * 100) / 100;
        return [
          node.dataset.handle!,
          {
            left: round(left!),
            top: round(top!),
            width: round(width!),
            height: round(height!),
            size: round(size),
            x: round(x),
            y: round(y),
          },
        ];
      }),
  );
}

it("keeps the size of the marks and of what a press can hit at every zoom", () => {
  const shape = createShape("s", "rect", createFrame(0, 0, 3000, 2000));
  for (const zoom of [0.5, 1, 4]) {
    const shown = areas(createHandles(document, shape, { labels, scale: 10, zoom }), zoom);
    const [w, h] = [300 * zoom, 200 * zoom];
    expect(shown.get("shape:nw")).toEqual({ left: -12, top: -12, width: 24, height: 24, size: 10, x: 0, y: 0 });
    expect(shown.get("shape:e")).toEqual({ left: w - 12, top: h / 2 - 12, width: 24, height: 24, size: 10, x: w, y: h / 2 });
    // A circle whose center is 20 px above the edge. Its area ends where that of the handle on the edge starts.
    expect(shown.get("rotate")).toEqual({ left: w / 2 - 12, top: -36, width: 24, height: 24, size: 16, x: w / 2, y: -20 });
  }
});

it("gives a finger 44 px to press, and shows the same marks", () => {
  const shape = createShape("s", "roundRect", createFrame(0, 0, 3000, 2000));
  const adjustments = { handles: shapeAdjustmentHandles, move: moveShapeAdjustment };
  const options = { labels, scale: 10, adjustments, coarse: true };
  const shown = areas(createHandles(document, shape, options), 1);
  expect(shown.get("shape:nw")).toEqual({ left: -22, top: -22, width: 44, height: 44, size: 10, x: 0, y: 0 });
  // Its area still ends where that of the handle on the edge starts.
  expect(shown.get("rotate")).toEqual({ left: 128, top: -66, width: 44, height: 44, size: 16, x: 150, y: -30 });
  // The adjustment is 33 px from the corner, and they share the way between them.
  expect(shown.get("adjust:0")!.width).toBeCloseTo(33, 0);
  expect([...fittingDirections(88, 87, true)]).toEqual(["nw", "n", "ne", "sw", "s", "se"]);
  const small = createHandles(document, createShape("s", "rect", createFrame(0, 0, 600, 600)), options);
  expect(areas(small, 1).get("shape:nw")).toMatchObject({ left: -24, width: 44 });
  expect(areas(small, 1).has("shape:n")).toBe(false);
  fitHandles(small, 2);
  expect(areas(small, 2).has("shape:n")).toBe(true);
});

it("lets the borders of a table reach into the cells for a finger, and leaves the middle of the cells", () => {
  const table = createTable("t", createFrame(0, 0, 3000, 1000), 2, 2);
  const border = (index: number, coarse: boolean) => {
    const node = createHandles(document, table, { labels, scale: 10, coarse }).querySelector<HTMLElement>(
      `[data-handle="column:${index}"]`,
    )!;
    return [pixels(node.style.left), pixels(node.style.width)];
  };
  expect([border(0, false), border(1, false)]).toEqual([
    [147, 6],
    [294, 6],
  ]);
  expect([border(0, true), border(1, true)]).toEqual([
    [128, 44],
    [278, 22],
  ]);
});

it("leaves the middle of a small element free, and drops the edges before the corners", () => {
  expect([...fittingDirections(48, 48)]).toHaveLength(8);
  expect([...fittingDirections(47, 48)]).toEqual(["nw", "ne", "w", "e", "sw", "se"]);
  expect([...fittingDirections(48, 47)]).toEqual(["nw", "n", "ne", "sw", "s", "se"]);
  expect([...fittingDirections(0, 0)]).toEqual(["nw", "ne", "sw", "se"]);
  const shape = createShape("s", "rect", createFrame(0, 0, 3000, 2000));
  const host = createHandles(document, shape, { labels, scale: 10, zoom: 0.1 });
  const shown = areas(host, 0.1);
  expect([...shown.keys()]).toEqual(["shape:nw", "shape:ne", "shape:sw", "shape:se", "rotate"]);
  // The element is 30 by 20 px on the screen.
  expect(shown.get("shape:nw")).toMatchObject({ left: -14, width: 24, x: 0, y: 0 });
  expect(shown.get("shape:nw")!.left + 24).toBe(10);
  expect(shown.get("shape:se")!.left).toBe(20);
  expect(shown.get("shape:nw")!.top + 24).toBeCloseTo(20 / 3, 1);
  expect(shown.get("shape:se")!.top).toBeCloseTo(40 / 3, 1);
  // A change of the zoom shows them again, on the same nodes.
  const edge = host.querySelector<HTMLElement>('[data-handle="shape:n"]')!;
  expect(edge.hidden).toBe(true);
  fitHandles(host, 1);
  expect(edge.hidden).toBe(false);
});

it("keeps the areas of handles that are close together apart", () => {
  const adjustments = { handles: shapeAdjustmentHandles, move: moveShapeAdjustment };
  // The adjustment of a round corner is a sixth of the shorter side from the corner.
  const shown = areas(
    createHandles(document, createShape("s", "roundRect", createFrame(0, 0, 3000, 1200)), { labels, scale: 10, adjustments }),
    1,
  );
  const adjust = shown.get("adjust:0")!;
  expect(adjust.x).toBeCloseTo(20, 0);
  expect(adjust.width).toBeCloseTo(20, 0);
  expect(adjust.size).toBe(10);
  // The two ends of a short line, 12 px apart.
  const line = areas(createHandles(document, createLine("l", { x: 0, y: 0 }, { x: 120, y: 0 }), { labels, scale: 10 }), 1);
  expect(line.get("line:start")!.left + 24).toBe(4);
  expect(line.get("line:end")!.left).toBe(8);
});

it("puts the handles of a group on the box of its children, also when they moved out of its frame", () => {
  const group = createGroup("g", [createShape("a", "rect", createFrame(0, 0, 1000, 1000))]);
  group.children.push(createShape("b", "rect", createFrame(2000, 1000, 1000, 1000)));
  expect(createHandles(document, group, { labels, scale: 10 }).style.width).toBe("300px");
});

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
    expect(move.style[position]).toBe("100%");
    for (const zoom of [0.5, 2])
      expect(pixels(resize.style[position], zoom) + pixels(resize.style[size], zoom)).toBe(axis === "column" ? 300 : 200);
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
  expect(pixels(row.style.left)).toBeGreaterThanOrEqual(200);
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
    new Set(["shape", "rotate", "adjust", "segment", "line", "table", "row", "column", "image", "crop", "group"]),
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
  const mark = (handle: HTMLElement) => handle.querySelector<HTMLElement>(".cx-mark")!.style;
  for (const handle of all) expect(mark(handle).boxShadow, handle.dataset.handle).toContain(MARKS.halo);
  const filled = (nodes: HTMLElement[]) =>
    nodes.filter((node) => mark(node).background === MARKS.accent).map((node) => node.dataset.handle);
  expect(filled(handles(image))).toEqual([]);
  expect(filled(handles(image, "crop"))).toHaveLength(4);
  expect(filled(handles(line))).toEqual([formatHandle({ kind: "line", end: "end" })]);
});

// Adding, moving, bending and removing the points of a freeform one by one. What a person does not touch keeps the
// formulas that the document has for it.
import {
  addCustomGeometryPoint,
  bendCustomGeometrySegment,
  customGeometryPoints,
  customGeometrySegments,
  removeCustomGeometryPoint,
  straightenCustomGeometrySegment,
} from "@ptica/core/app-api";
import { geometryOutline } from "@ptica/drawingml/geometry";
import { expect, it } from "vitest";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  moveCustomGeometryVertex,
  type Operation,
  validateDeck,
} from "./model.ts";
import type { CustomGeometry, ShapeElement } from "./schema.ts";

type Commands = CustomGeometry["paths"][number]["commands"];
const SIZE = { cx: 2000000, cy: 1000000 };

/** A freeform on a path of 100 by 100, whose units are 20000 by 10000 EMU. */
function freeform(commands: Commands, more: Partial<CustomGeometry> = {}): { editor: Editor; shape: () => ShapeElement } {
  const customGeometry: CustomGeometry = {
    adjustments: [],
    guides: [["third", "*/ 100 1 3"]],
    handles: [],
    connections: [],
    rect: ["l", "t", "r", "b"],
    paths: [{ w: "100", h: "100", commands }],
    ...more,
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("curve", "rect", createFrame(0, 0, SIZE.cx, SIZE.cy), { customGeometry })]));
  const editor = new Editor(deck);
  return { editor, shape: () => editor.drawingDeck().slides[0]!.elements[0] as ShapeElement };
}
const commandsOf = (shape: ShapeElement) => shape.customGeometry!.paths[0]!.commands;
function run(editor: Editor, operations: Operation[] | undefined): void {
  expect(editor.transact({ operations: operations! })).toMatchObject({ ok: true });
  expect(validateDeck(editor.deck)).toEqual([]);
}
const outline = ({ customGeometry, frame, adjustments }: ShapeElement) =>
  geometryOutline(customGeometry!, frame.cx, frame.cy, adjustments).paths.at(-1)!.d;
/** Points along the outline, close together. */
function trace(shape: ShapeElement): [number, number][] {
  return customGeometrySegments(shape).flatMap(({ d }) => {
    const all = [...d.matchAll(/(-?[\d.e-]+) (-?[\d.e-]+)/gu)].map((pair): [number, number] => [Number(pair[1]), Number(pair[2])]);
    return Array.from({ length: 101 }, (_, i) => {
      let points = all;
      const along = (a: number, b: number) => a + ((b - a) * i) / 100;
      while (points.length > 1)
        points = points.slice(1).map(([x, y], j): [number, number] => [along(points[j]![0], x), along(points[j]![1], y)]);
      return points[0]!;
    });
  });
}
/** How far the outline of one shape is from that of another. */
const apart = (a: ShapeElement, b: ShapeElement) => {
  const other = trace(b);
  const distance = ([x, y]: [number, number]) =>
    Math.min(
      ...other.slice(1).map(([ex, ey], i) => {
        const [sx, sy] = other[i]!;
        const length = (ex - sx) ** 2 + (ey - sy) ** 2;
        const t = length ? Math.max(0, Math.min(1, ((x - sx) * (ex - sx) + (y - sy) * (ey - sy)) / length)) : 0;
        return Math.hypot(sx + (ex - sx) * t - x, sy + (ey - sy) * t - y);
      }),
    );
  return Math.max(...trace(a).map(distance));
};

const OPEN: Commands = [
  ["moveTo", "0", "100"],
  ["lnTo", "third", "50"],
  ["cubicBezTo", "50", "0", "80", "0", "90", "50"],
  ["quadBezTo", "95", "80", "100", "100"],
];
const TRIANGLE: Commands = [["moveTo", "0", "100"], ["lnTo", "50", "0"], ["lnTo", "100", "100"], ["close"]];
/** A closed curve that comes back to its first point before it closes, as a curve drawn here does. */
const LEAF: Commands = [
  ["moveTo", "0", "50"],
  ["cubicBezTo", "0", "0", "50", "0", "50", "0"],
  ["cubicBezTo", "80", "0", "100", "20", "100", "50"],
  ["cubicBezTo", "100", "90", "0", "100", "0", "50"],
  ["close"],
];

it("puts a point on a line and on curves without changing the outline, and keeps the formulas of the others", () => {
  const { editor, shape } = freeform(OPEN);
  for (const [segment, kind] of [
    [2, "quadBezTo"],
    [1, "cubicBezTo"],
    [0, "lnTo"],
  ] as const) {
    const before = shape();
    const { operations, vertex } = addCustomGeometryPoint(before, segment);
    run(editor, operations);
    expect(apart(shape(), before)).toBeLessThan(SIZE.cx / 10000);
    const { x, y } = customGeometrySegments(before)[segment]!;
    const added = customGeometryPoints(shape()).find(({ index }) => index === vertex)!;
    expect([Math.abs(added.x - x) <= 1, Math.abs(added.y - y) <= 1, added.anchors]).toEqual([true, true, undefined]);
    expect(commandsOf(shape()).filter(([name]) => name === kind).length).toBe(
      commandsOf(before).filter(([name]) => name === kind).length + 1,
    );
  }
  const commands = commandsOf(shape());
  expect([commands[0], commands[2], commands[4]!.slice(-2), commands[6]!.slice(-2)]).toEqual([
    ["moveTo", "0", "100"],
    ["lnTo", "third", "50"],
    ["90", "50"],
    ["100", "100"],
  ]);
});

it("puts a point where the person presses, and on the line that closes a path", () => {
  const { editor, shape } = freeform(TRIANGLE);
  expect(customGeometrySegments(shape())).toHaveLength(3);
  run(editor, addCustomGeometryPoint(shape(), 2, { x: 500000, y: 1010000 }).operations);
  expect(commandsOf(shape())).toEqual([...TRIANGLE.slice(0, 3), ["lnTo", "25", "100"], ["close"]]);
  expect(customGeometrySegments(shape())).toHaveLength(4);
});

it("takes the control points along with a point on the outline, and the two ends of a closed curve as one", () => {
  const { editor, shape } = freeform(LEAF);
  // The first point shows once, though the path has it twice.
  expect(customGeometryPoints(shape()).filter(({ anchors }) => !anchors)).toHaveLength(3);
  run(editor, moveCustomGeometryVertex(shape(), 0, { x: 200000, y: 600000 }));
  expect(commandsOf(shape())).toEqual([
    ["moveTo", "10", "60"],
    ["cubicBezTo", "10", "10", "50", "0", "50", "0"],
    LEAF[2],
    ["cubicBezTo", "100", "90", "10", "110", "10", "60"],
    ["close"],
  ]);
  const before = shape();
  run(editor, moveCustomGeometryVertex(before, 1, { x: 0, y: 0 }));
  expect(commandsOf(shape())).toEqual(commandsOf(before).with(1, ["cubicBezTo", "0", "0", "50", "0", "50", "0"]));
});

it("bends a line and a curve through the pointer, and makes them straight again", () => {
  const { editor, shape } = freeform(TRIANGLE);
  for (const segment of [0, 2]) {
    const { x, y } = customGeometrySegments(shape())[segment]!;
    run(editor, bendCustomGeometrySegment(shape(), segment, { x: 40000, y: -30000 }));
    const bent = customGeometrySegments(shape())[segment]!;
    expect(bent.curved).toBe(true);
    expect([Math.abs(bent.x - x - 40000) < 2, Math.abs(bent.y - y + 30000) < 2]).toEqual([true, true]);
  }
  expect(commandsOf(shape()).at(-2)!.slice(-2)).toEqual(["0", "100"]);
  expect(customGeometrySegments(shape())).toHaveLength(3);
  for (const segment of [0, 2]) run(editor, straightenCustomGeometrySegment(shape(), segment));
  expect(customGeometrySegments(shape()).map(({ curved }) => curved)).toEqual([false, false, false]);
  expect(straightenCustomGeometrySegment(shape(), 1)).toEqual([]);
  expect(commandsOf(shape())).toEqual([...TRIANGLE.slice(0, 3), ["lnTo", "0", "100"], ["close"]]);
  const quad = freeform(OPEN);
  const { x } = customGeometrySegments(quad.shape())[2]!;
  run(quad.editor, bendCustomGeometrySegment(quad.shape(), 2, { x: 10000, y: 0 }));
  expect(customGeometrySegments(quad.shape())[2]!.x).toBeCloseTo(x + 10000, 0);
});

it("takes a point away and joins its neighbors, also at the ends", () => {
  const removed = (commands: Commands, vertex: number) => {
    const { editor, shape } = freeform(commands);
    run(editor, removeCustomGeometryPoint(shape(), vertex));
    return commandsOf(shape());
  };
  expect(removed(OPEN, 0)).toEqual([["moveTo", "third", "50"], ...OPEN.slice(2)]);
  expect(removed(OPEN, 6)).toEqual(OPEN.slice(0, 3));
  // A line and a curve join as one curve that arrives as the old one did.
  expect(removed(OPEN, 1)).toEqual([OPEN[0], ["cubicBezTo", "0", "100", "80", "0", "90", "50"], OPEN[3]]);
  expect(removed([...TRIANGLE.slice(0, 3), ["lnTo", "60", "110"], ["close"]], 3)).toEqual(TRIANGLE);
  expect(removed([...TRIANGLE.slice(0, 3), ["lnTo", "60", "110"], ["close"]], 0)).toEqual([
    ["moveTo", "50", "0"],
    ["lnTo", "100", "100"],
    ["lnTo", "60", "110"],
    ["close"],
  ]);
  const closed: Commands = [...LEAF.slice(0, 3), ["lnTo", "80", "90"], ["cubicBezTo", "70", "100", "0", "100", "0", "50"], ["close"]];
  expect(removed(closed, 0)).toEqual([
    ["moveTo", "50", "0"],
    ...closed.slice(2, 4),
    ["cubicBezTo", "70", "100", "50", "0", "50", "0"],
    ["close"],
  ]);
});

it("keeps the last points of a path, and takes no control point away", () => {
  const triangle = freeform(TRIANGLE).shape();
  expect([0, 1, 2].map((vertex) => removeCustomGeometryPoint(triangle, vertex))).toEqual([undefined, undefined, undefined]);
  const line = freeform(OPEN.slice(0, 2)).shape();
  expect([0, 1].map((vertex) => removeCustomGeometryPoint(line, vertex))).toEqual([undefined, undefined]);
  expect(removeCustomGeometryPoint(freeform(OPEN).shape(), 2)).toBeUndefined();
  expect(() => removeCustomGeometryPoint(line, 9)).toThrow(expect.objectContaining({ code: "invalid-geometry-vertex" }));
});

it("goes on after an arc, which has no point of its own at its end", () => {
  // Half a circle from the left to the right, in units of the path.
  const { editor, shape } = freeform([
    ["moveTo", "0", "50"],
    ["arcTo", "50", "50", "10800000", "10800000"],
    ["lnTo", "100", "100"],
    ["lnTo", "0", "100"],
    ["close"],
  ]);
  const segments = customGeometrySegments(shape());
  expect(segments.map(({ d }) => d.replace(/\d+\.\d+/gu, (n) => String(Math.round(Number(n)))))).toEqual([
    "M 2000000 500000 L 2000000 1000000",
    "M 2000000 1000000 L 0 1000000",
    "M 0 1000000 L 0 500000",
  ]);
  run(editor, removeCustomGeometryPoint(shape(), 1));
  expect(commandsOf(shape()).map(([name]) => name)).toEqual(["moveTo", "arcTo", "lnTo", "close"]);
});

it("drops the guide that it wrote for a point when the point goes away", () => {
  const { editor, shape } = freeform(OPEN);
  const { operations, vertex } = addCustomGeometryPoint(shape(), 0, { x: 123457, y: 900001 });
  run(editor, operations);
  expect(shape().customGeometry!.guides.length).toBeGreaterThan(1);
  run(editor, removeCustomGeometryPoint(shape(), vertex));
  expect(shape().customGeometry).toEqual(freeform(OPEN).shape().customGeometry);
});

it.each([3, 14, 25])("takes back and repeats any edits of the points: %i", (seed) => {
  let value = seed;
  const random = (below: number) => {
    value = (Math.imul(value, 1664525) + 1013904223) >>> 0;
    return Math.floor((value / 2 ** 32) * below);
  };
  const { editor, shape } = freeform(random(2) ? LEAF : OPEN);
  const before = editor.deck;
  for (let i = 0; i < 40; i++) {
    const place = { x: random(SIZE.cx), y: random(SIZE.cy) };
    const points = customGeometryPoints(shape()),
      segment = random(customGeometrySegments(shape()).length);
    const { index } = points[random(points.length)]!;
    run(
      editor,
      [
        () => addCustomGeometryPoint(shape(), segment, random(2) ? place : undefined).operations,
        () => bendCustomGeometrySegment(shape(), segment, { x: place.x / 10, y: place.y / 10 }, place),
        () => straightenCustomGeometrySegment(shape(), segment),
        () => removeCustomGeometryPoint(shape(), index) ?? [],
        () => moveCustomGeometryVertex(shape(), index, place),
      ][random(5)]!(),
    );
    expect(outline(shape())).not.toContain("NaN");
  }
  const after = editor.deck;
  while (editor.canUndo) editor.undo();
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) editor.redo();
  expect(editor.deck).toEqual(after);
});

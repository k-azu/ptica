import { addConnector, type LinePoint, presetOutline, setConnectorKind, shapeOutline } from "@ptica/core/engine";
import { connectorPathPoints, moveShapeAdjustment, shapeAdjustmentHandles } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createShape, createSlide, Editor, type ShapeElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { type DragKeys, type DragLabels, DragSession } from "./index.ts";

const labels: DragLabels = {
  move: "Move",
  copy: "Copy",
  transform: "Transform",
  adjust: "Adjust the shape",
  detour: "Add a detour",
  bend: "Bend",
  resizeTable: "Resize the table",
};
const adjustments = { handles: shapeAdjustmentHandles, move: moveShapeAdjustment };

/** A curve from the right side of one shape to the left side of another, with its bend in the middle. */
function curve() {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
    ]),
  );
  const editor = new Editor(deck);
  const line = () => editor.deck.slides[0]!.elements[2] as ShapeElement;
  editor.transact({ operations: addConnector(deck, "c", "a", "b") });
  editor.transact({ operations: setConnectorKind(editor.deck, line(), "curved") });
  const drag = (by: LinePoint, keys: DragKeys) =>
    new DragSession({
      labels,
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 0, y: 0 },
      emuPerPixel: 10000,
      adjustments,
    }).commit(by, { snap: false, ...keys });
  return { editor, line, drag };
}

it.each([
  ["across the bend", { x: 40, y: 0 }, {}],
  ["along the bend", { x: 40, y: 90 }, {}],
  ["with Shift", { x: 40, y: 0 }, { constrain: true }],
] as const)("moves the bend of a curve and adds none, dragged %s", (_name, by, keys) => {
  const { editor, line, drag } = curve();
  const before = line();
  expect(drag(by, keys)?.ok).toBe(true);
  expect(line().routing).toBeUndefined();
  expect(connectorPathPoints(line())).toEqual([
    { x: 1000000, y: 500000 },
    { x: 2400000, y: 500000 },
    { x: 2400000, y: 2500000 },
    { x: 3000000, y: 2500000 },
  ]);
  editor.undo();
  expect(line()).toEqual(before);
});

it("puts the handle of a bend on the curve, also of one with several bends", () => {
  for (const geometry of ["curvedConnector3", "curvedConnector4", "curvedConnector5"] as const) {
    const preset = createShape("c", geometry, createFrame(0, 0, 4000000, 2000000));
    // The points where the parts of the path meet, which the preset gives without the code under test.
    const joints = [...presetOutline(geometry, 4000000, 2000000).paths[0]!.d.matchAll(/ ([-\d.]+) ([-\d.]+)(?= C)/g)].map(([, x, y]) => ({
      x: Number(x),
      y: Number(y),
    }));
    const handles = shapeAdjustmentHandles(preset).map(({ x, y }) => ({ x, y }));
    expect(handles.length).toBeGreaterThan(0);
    for (const handle of handles) expect(joints).toContainEqual(handle);
  }
  const { line } = curve();
  const [handle] = shapeAdjustmentHandles(line());
  expect(shapeOutline(line()).paths[0]!.d).toContain(` ${handle!.x} ${handle!.y} C`);
});

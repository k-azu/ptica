import {
  autoFitTextBox,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  resizeShape,
  shapeOutline,
} from "@ptica/core/engine";
import { expect, it } from "vitest";
import { customGeometryVertices, moveCustomGeometryVertex } from "./custom-geometry.ts";
import { Editor, validateDeck } from "./model.ts";
import type { CustomGeometry, ShapeElement } from "./schema.ts";
import { moveShapeAdjustment, setShapeAdjustments, shapeAdjustmentHandles } from "./shape-adjustments.ts";

const geometry: CustomGeometry = {
  adjustments: [["bend", "val 50"]],
  guides: [
    ["px", "*/ bend w 100"],
    ["py", "*/ bend h 100"],
  ],
  handles: [{ kind: "xy", position: ["px", "py"], controls: [{ axis: "x", name: "bend", min: "0", max: "100" }] }],
  rect: ["l", "t", "r", "b"],
  connections: [["hc", "t", "3cd4"]],
  paths: [
    {
      w: "100",
      h: "100",
      commands: [["moveTo", "0", "100"], ["cubicBezTo", "bend", "0", "100", "0", "100", "100"], ["lnTo", "0", "100"], ["close"]],
    },
  ],
};
function setup() {
  const shape = createShape("curve", "rect", createFrame(0, 0, 2000000, 1000000), { customGeometry: geometry });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [shape]));
  return { shape, deck };
}
it("制御点の変更だけを保存し、Undo/Redoで原本の式へ戻せる", () => {
  const { deck } = setup();
  const editor = new Editor(deck),
    before = editor.deck;
  const shape = () => editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(editor.transact({ operations: moveCustomGeometryVertex(shape(), 1, { x: 800000, y: 100000 }) }).ok).toBe(true);
  expect(shape().customGeometry!.paths[0]!.commands[1]).toEqual(["cubicBezTo", "40", "10", "100", "0", "100", "100"]);
  expect(customGeometryVertices(shape())[1]).toMatchObject({ x: 800000, y: 100000 });
  expect(shape().customGeometry!.guides).toEqual(geometry.guides);
  const after = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
  const handle = shapeAdjustmentHandles(shape()).find((h) => h.kind === "vertex")!;
  expect(editor.transact({ operations: moveShapeAdjustment(shape(), handle.index, { x: 400000, y: 900000 }) }).ok).toBe(true);
  expect(customGeometryVertices(shape())[0]).toMatchObject({ x: 400000, y: 900000 });
});

it("原本の調整ハンドルも編集でき、未定義の式は検証で拒否する", () => {
  const { deck, shape } = setup();
  const editor = new Editor(deck);
  expect(editor.transact({ operations: setShapeAdjustments(shape, { bend: 70 }) }).ok).toBe(true);
  const current = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(current.customGeometry!.adjustments).toEqual([["bend", "val 70"]]);
  expect(shapeOutline(current).paths[0]!.d).toContain("C 1400000 0");
  const bad = structuredClone(deck);
  (bad.slides[0]!.elements[0] as ShapeElement).customGeometry!.guides[0] = ["px", "val absent"];
  expect(validateDeck(bad).some((d) => d.code === "invalid-custom-geometry")).toBe(true);
});

it("小さなパス座標系でも1EMUずつ動かせ、再編集でガイドが増殖しない", () => {
  const { deck } = setup();
  const editor = new Editor(deck);
  const shape = () => editor.deck.slides[0]!.elements[0] as ShapeElement;
  for (let i = 1; i <= 20; i++) {
    expect(editor.transact({ operations: moveCustomGeometryVertex(shape(), 1, { x: 1000000 + i, y: i }) }).ok).toBe(true);
    expect(customGeometryVertices(shape())[1]!.x).toBeCloseTo(1000000 + i, 6);
    expect(customGeometryVertices(shape())[1]!.y).toBeCloseTo(i, 6);
    expect(shape().customGeometry!.guides).toHaveLength(geometry.guides.length + 2);
  }
  expect(shape().customGeometry!.guides.slice(0, geometry.guides.length)).toEqual(geometry.guides);
  expect(validateDeck(editor.deck)).toEqual([]);
});

it("共有されたガイドは編集せず、衝突しない制御点のガイドを追加する", () => {
  const { deck, shape } = setup();
  shape.customGeometry = structuredClone(shape.customGeometry!);
  shape.customGeometry.guides.push(["cupptxVertex1X", "val 50"]);
  shape.customGeometry.paths[0]!.commands[1] = ["cubicBezTo", "cupptxVertex1X", "0", "cupptxVertex1X", "0", "100", "100"];
  const editor = new Editor(deck);
  expect(editor.transact({ operations: moveCustomGeometryVertex(shape, 1, { x: 1000001, y: 0 }) }).ok).toBe(true);
  const current = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(customGeometryVertices(current)[1]!.x).toBeCloseTo(1000001, 6);
  expect(customGeometryVertices(current)[2]!.x).toBe(1000000);
  expect(current.customGeometry!.guides).toContainEqual(["cupptxVertex1X", "val 50"]);
});

it("自由形状の文字領域を使って本文に合わせた寸法へ調整する", () => {
  const { deck, shape } = setup();
  shape.text = createTextBody([createParagraph([createTextRun("本文")])], { autofit: { kind: "resizeShape" } });
  shape.customGeometry = { ...geometry, rect: ["l", "hd4", "r", "b"] };
  const editor = new Editor(deck);
  const operations = autoFitTextBox(editor.deck, shape.id, () => ({ width: 1000000, height: 600000 }));
  expect(editor.transact({ operations }).ok).toBe(true);
  expect((editor.deck.slides[0]!.elements[0] as ShapeElement).frame.cy).toBe(800000);
});

it.each([1, 11, 23])("制御点・調整・拡縮のランダム列を完全にUndo/Redoできる: %i", (seed) => {
  const { deck } = setup();
  const editor = new Editor(deck),
    before = editor.deck;
  let value = seed;
  for (let i = 0; i < 30; i++) {
    value = (Math.imul(value, 1664525) + 1013904223) >>> 0;
    const shape = editor.deck.slides[0]!.elements[0] as ShapeElement;
    const ops =
      i % 3 === 0
        ? moveCustomGeometryVertex(shape, value % 5, { x: value % 2000000, y: value % 1000000 })
        : i % 3 === 1
          ? setShapeAdjustments(shape, { bend: value % 100 })
          : resizeShape(shape, "se", value % 10000, value % 10000);
    expect(editor.transact({ operations: ops }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

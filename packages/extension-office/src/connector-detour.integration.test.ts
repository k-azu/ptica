import { expect, it } from "vitest";
import { connectorPathPoints, lineEndpoints } from "./app-api.ts";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  moveShapeAdjustment,
  SCHEMA_VERSION,
  type ShapeElement,
} from "./model.ts";

it("幅0の折れ線を外側へ引き出しても端点を固定し、Undo/Redoで復元する", () => {
  const deck = createEmptyDeck();
  const original = createShape("c", "bentConnector3", createFrame(2000000, 1000000, 0, 3000000));
  deck.slides.push(createSlide("s", [original]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: moveShapeAdjustment(original, 0, { x: 1000000, y: 1500000 }) }).ok).toBe(true);
  const shape = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(connectorPathPoints(shape)).toEqual([
    { x: 2000000, y: 1000000 },
    { x: 3000000, y: 1000000 },
    { x: 3000000, y: 4000000 },
    { x: 2000000, y: 4000000 },
  ]);
  expect(lineEndpoints(shape)).toEqual(lineEndpoints(original));
  const after = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(deck);
  editor.redo();
  expect(editor.deck).toEqual(after);
});

it("途中の辺に迂回を追加し、その辺の編集・端点移動・接続追従をUndo/Redoできる", async () => {
  const { insertConnectorDetour, moveLineEnd } = await import("@ptica/core/engine");
  const { shapeAdjustmentHandles, moveBy } = await import("./model.ts");
  const deck = createEmptyDeck();
  const original = createShape("c", "bentConnector3", createFrame(1000000, 1000000, 4000000, 3000000));
  deck.slides.push(createSlide("s", [original, createShape("target", "rect", createFrame(5000000, 3500000, 1000000, 1000000))]));
  const editor = new Editor(deck),
    get = () => editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(editor.transact({ operations: insertConnectorDetour(get(), 0, { x: 3000000, y: 1500000 }) }).ok).toBe(true);
  expect(connectorPathPoints(get())).toHaveLength(8);
  expect(shapeAdjustmentHandles(get())).toHaveLength(5);
  expect(lineEndpoints(get())).toEqual(lineEndpoints(original));
  const middle = shapeAdjustmentHandles(get())[2]!;
  expect(editor.transact({ operations: moveShapeAdjustment(get(), 2, { x: middle.x + 200000, y: middle.y }) }).ok).toBe(true);
  expect(lineEndpoints(get())).toEqual(lineEndpoints(original));
  expect(editor.transact({ operations: moveLineEnd(editor.deck, "c", "end", { x: 5000000, y: 4000000 }) }).ok).toBe(true);
  expect(editor.transact({ operations: moveBy(editor.deck, ["target"], 500000, 500000) }).ok).toBe(true);
  expect(lineEndpoints(get())).toEqual({ start: lineEndpoints(original).start, end: { x: 5500000, y: 4500000 } });
  expect(connectorPathPoints(get())).toHaveLength(8);
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(deck);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});
it("v5文書は形を保持して移行し、v5へ新しい経路を紛れ込ませない", async () => {
  const { migrateDeck } = await import("./model.ts");
  const old = { ...createEmptyDeck(), schemaVersion: 5 };
  old.slides.push(createSlide("s", [createShape("c", "bentConnector3", createFrame(0, 0, 0, 1000000))]));
  const migrated = migrateDeck(old);
  expect(migrated).toEqual({ ...old, schemaVersion: SCHEMA_VERSION });
  expect(old.schemaVersion).toBe(5);
  const editor = new Editor(migrated),
    c = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(editor.transact({ operations: moveShapeAdjustment(c, 0, { x: 500000, y: 500000 }) }).ok).toBe(true);
  expect(() => migrateDeck({ ...editor.deck, schemaVersion: 5 })).toThrow(/Legacy/);
});
it("迂回の追加と各辺の編集を混ぜたランダム操作列を完全にUndo/Redoする", async () => {
  const { insertConnectorDetour } = await import("@ptica/core/engine");
  const { shapeAdjustmentHandles } = await import("./model.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("c", "bentConnector3", createFrame(1000000, 1000000, 0, 3000001))]));
  const editor = new Editor(deck),
    snapshots = [editor.deck];
  let seed = 41;
  for (let i = 0; i < 32; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const shape = editor.deck.slides[0]!.elements[0] as ShapeElement,
      handles = shapeAdjustmentHandles(shape),
      h = handles[seed % handles.length]!;
    const point = { x: h.x + (seed % 900001) - 450000, y: h.y + (seed % 700001) - 350000 };
    const operations = i % 5 === 0 ? insertConnectorDetour(shape, h.index, point) : moveShapeAdjustment(shape, h.index, point);
    const result = editor.transact({ operations });
    expect(result.ok, JSON.stringify(result)).toBe(true);
    expect(lineEndpoints(editor.deck.slides[0]!.elements[0] as ShapeElement)).toEqual(lineEndpoints(shape));
    snapshots.push(editor.deck);
  }
  for (let i = snapshots.length - 2; i >= 0; i--) {
    editor.undo();
    expect(editor.deck).toEqual(snapshots[i]);
  }
  for (let i = 1; i < snapshots.length; i++) {
    editor.redo();
    expect(editor.deck).toEqual(snapshots[i]);
  }
});
it("形の変更では迂回を外し、Undoで経路も復元する", () => {
  const deck = createEmptyDeck(),
    shape = createShape("c", "bentConnector3", createFrame(0, 0, 0, 1000000));
  deck.slides.push(createSlide("s", [shape]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: moveShapeAdjustment(shape, 0, { x: 500000, y: 500000 }) }).ok).toBe(true);
  const before = editor.deck;
  expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "c", props: { geometry: "line" } }] }).ok).toBe(true);
  expect((editor.deck.slides[0]!.elements[0] as ShapeElement).connectorPath).toBeUndefined();
  expect(lineEndpoints(editor.deck.slides[0]!.elements[0] as ShapeElement)).toEqual(
    lineEndpoints(before.slides[0]!.elements[0] as ShapeElement),
  );
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it.each([0, 5400000, 10800000, 16200000])("回転角%i・反転・奇数EMUでも、迂回を作って端点を保持する", (rot) => {
  for (const flipH of [false, true])
    for (const flipV of [false, true]) {
      const original = createShape("c", "bentConnector3", { ...createFrame(1000000, 1000000, 0, 3000001), rot, flipH, flipV });
      const deck = createEmptyDeck();
      deck.slides.push(createSlide("s", [original]));
      const editor = new Editor(deck);
      const result = editor.transact({ operations: moveShapeAdjustment(original, 0, { x: -1000001, y: 1500000 }) });
      expect(result.ok, JSON.stringify(result)).toBe(true);
      expect(lineEndpoints(editor.deck.slides[0]!.elements[0] as ShapeElement)).toEqual(lineEndpoints(original));
    }
});
it("経路の不正な斜線・範囲外頂点を受け付けず、文書を変更しない", () => {
  const original = createShape("c", "bentConnector3", createFrame(0, 0, 0, 3000000)),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [original]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: moveShapeAdjustment(original, 0, { x: 1000000, y: 1500000 }) }).ok).toBe(true);
  const before = editor.deck,
    path = (before.slides[0]!.elements[0] as ShapeElement).connectorPath!;
  for (const point of [
    { x: 500000, y: 100000 },
    { x: path.width + 1, y: 0 },
  ]) {
    const invalid = { ...path, points: path.points.map((p, i) => (i === 1 ? point : p)) };
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "c", props: { connectorPath: invalid } }] }).ok).toBe(
      false,
    );
    expect(editor.deck).toEqual(before);
  }
});

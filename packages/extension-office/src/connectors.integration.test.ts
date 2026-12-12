import { duplicateSlide, isLineGeometry, lineConnectionSites, moveLineEnd, PRESET_NAMES } from "@ptica/core/engine";
import { expect, it } from "vitest";
import { lineEndpoints } from "./app-api.ts";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createLine,
  createShape,
  createSlide,
  Editor,
  moveBy,
  moveShapeAdjustment,
  type ShapeElement,
  shapeAdjustmentHandles,
  validateDeck,
} from "./model.ts";

it("接続先の移動・削除に追従し、Undo/Redoは接続情報も復元する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "ellipse", createFrame(2000000, 0, 1000000, 1000000)),
    ]),
  );
  const e = new Editor(deck),
    initial = e.deck;
  expect(e.transact({ operations: addConnector(e.deck, "c", "a", "b") }).ok).toBe(true);
  const connected = e.deck;
  expect(e.transact({ operations: moveBy(e.deck, ["b"], 0, 500000) }).ok).toBe(true);
  const moved = e.deck;
  expect(lineEndpoints(moved.slides[0]!.elements[2] as ShapeElement).end).toEqual({ x: 2000000, y: 1000000 });
  e.undo();
  expect(e.deck).toEqual(connected);
  e.redo();
  expect(e.deck).toEqual(moved);
  expect(e.transact({ operations: [{ type: "deleteElement", elementId: "b" }] }).ok).toBe(true);
  expect((e.deck.slides[0]!.elements[1] as ShapeElement).connections?.end).toBeUndefined();
  e.undo();
  expect(e.deck).toEqual(moved);
  const preview = e.propose({ baseVersion: e.version, origin: "user", operations: moveBy(e.deck, ["a"], 0, 123456) });
  expect(preview.preview).not.toBeNull();
  expect(e.accept(preview).ok).toBe(true);
  expect(e.deck).toEqual(preview.preview);
  while (e.canUndo) e.undo();
  expect(e.deck).toEqual(initial);
});

it.each(PRESET_NAMES.filter(isLineGeometry))("%s の端点接続・接続先変形・解除・Undoを保持する", (geometry) => {
  const deck = createEmptyDeck();
  const line = { ...createLine("c", { x: 2000, y: 2000 }, { x: 5000, y: 6000 }), geometry };
  deck.slides.push(createSlide("s", [createShape("a", "hexagon", createFrame(0, 0, 1000, 1000)), line]));
  const e = new Editor(deck),
    before = e.deck;
  const get = () => e.deck.slides[0]!.elements[1] as ShapeElement;
  const fixed = lineEndpoints(line).end;
  const site = lineConnectionSites(e.deck, "c").find((p) => p.side === "right")!;
  expect(e.transact({ operations: moveLineEnd(e.deck, "c", "start", { x: site.x + 2, y: site.y + 1 }, 5) }).ok).toBe(true);
  expect(get().connections?.start).toEqual({ elementId: "a", side: "right" });
  expect(lineEndpoints(get()).end).toEqual(fixed);
  expect(
    e.transact({
      operations: [
        {
          type: "setElementProps",
          elementId: "a",
          props: { frame: { ...deck.slides[0]!.elements[0]!.frame, x: 7000, rot: 5400000, flipH: true } },
        },
      ],
    }).ok,
  ).toBe(true);
  const movedSite = lineConnectionSites(e.deck, "c").find((p) => p.side === "right")!;
  expect(lineEndpoints(get()).start).toEqual({ x: movedSite.x, y: movedSite.y });
  expect(lineEndpoints(get()).end).toEqual(fixed);
  const h = shapeAdjustmentHandles(get())[0];
  if (h) {
    const connections = get().connections;
    expect(e.transact({ operations: moveShapeAdjustment(get(), h.index, { x: h.x + 300, y: h.y + 300 }) }).ok).toBe(true);
    expect(get().connections).toEqual(connections);
  }
  expect(e.transact({ operations: moveLineEnd(e.deck, "c", "start", movedSite, null) }).ok).toBe(true);
  expect(get().connections).toBeUndefined();
  expect(validateDeck(e.deck)).toEqual([]);
  const after = e.deck;
  while (e.canUndo) e.undo();
  expect(e.deck).toEqual(before);
  while (e.canRedo) e.redo();
  expect(e.deck).toEqual(after);
});

it("フローチャートの結合子は通常図形、線・コネクタは接続先にしない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "flowChartConnector", createFrame(0, 0, 100, 100)),
      createShape("b", "flowChartOffpageConnector", createFrame(200, 0, 100, 100)),
      createShape("c", "bentConnector3", createFrame(400, 0, 100, 100)),
      createShape("d", "curvedConnector3", createFrame(600, 0, 100, 100)),
    ]),
  );
  expect(isLineGeometry("flowChartConnector")).toBe(false);
  expect(isLineGeometry("flowChartOffpageConnector")).toBe(false);
  expect(new Set(lineConnectionSites(deck, "c").map((p) => p.elementId))).toEqual(new Set(["a", "b"]));
});

it("旧形式の折れ線にも途中の調整ハンドルを使える", () => {
  const line = createLine("c", { x: 0, y: 0 }, { x: 1000, y: 500 }, { routing: "elbow" });
  const h = shapeAdjustmentHandles(line)[0]!;
  expect(h).toMatchObject({ x: 500, y: 250 });
  expect(moveShapeAdjustment(line, 0, { x: 750, y: 250 })[0]).toMatchObject({ props: { adjustments: { adj1: 75000 } } });
});
it("端点の接続と解除をUndoし、複製先のIDへ接続を振り直す", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000, 1000)),
      createShape("l", "line", createFrame(4000, 4000, 1000, 1000)),
    ]),
  );
  const e = new Editor(deck),
    before = e.deck;
  expect(e.transact({ operations: moveLineEnd(e.deck, "l", "start", { x: 1003, y: 501 }, 5) }).ok).toBe(true);
  expect((e.deck.slides[0]!.elements[1] as ShapeElement).connections?.start).toEqual({ elementId: "a", side: "right" });
  e.undo();
  expect(e.deck).toEqual(before);
  e.redo();
  expect(e.transact({ operations: duplicateSlide(e.deck, "s") }).ok).toBe(true);
  expect(validateDeck(e.deck)).toEqual([]);
  expect((e.deck.slides[1]!.elements[1] as ShapeElement).connections?.start?.elementId).toBe(e.deck.slides[1]!.elements[0]!.id);
});

it.each([5400000, 10800000, 16200000])("回転角%iの折れ線の端点移動は、奇数EMUでも固定側を動かさない", (rot) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createShape("c", "bentConnector3", { ...createFrame(2000000, 0, 2000000, 4000001), rot, flipV: true })]),
  );
  const editor = new Editor(deck);
  const original = lineEndpoints(deck.slides[0]!.elements[0] as ShapeElement);
  for (const point of [
    { x: 6000003, y: 5000001 },
    { x: 6000002, y: 5000002 },
    { x: 5000000, y: 1000001 },
  ]) {
    expect(editor.transact({ operations: moveLineEnd(editor.deck, "c", "end", point, null) }).ok).toBe(true);
    expect(lineEndpoints(editor.deck.slides[0]!.elements[0] as ShapeElement)).toEqual({ start: original.start, end: point });
  }
});

import { moveLineEnd, resetConnectorRoute } from "@ptica/core/engine";
import { connectorPathPoints, lineEndpoints, locateElement, moveShapeAdjustment } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  Editor,
  moveBy,
  type ShapeElement,
  shapeAdjustmentHandles,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { type DragLabels, type DragOptions, DragSession } from "./drag.ts";

const dragLabels: DragLabels = {
  move: "Move",
  copy: "Copy",
  transform: "Transform",
  adjust: "Adjust the shape",
  detour: "Add a detour",
  bend: "Bend",
  resizeTable: "Resize the table",
};

function dragWithAdjustments(options: Omit<DragOptions, "labels">) {
  return new DragSession({ ...options, labels: dragLabels, adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment } });
}

function setup(width = 4000000) {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("c", "bentConnector3", createFrame(1000000, 1000000, width, 2000000)),
      createShape("other", "bentConnector3", createFrame(2000000, 4000000, 4000000, 2000000), { adjustments: { adj1: 30000 } }),
    ]),
  );
  return new Editor(deck);
}
it.each([5000, 20000])("黄色いハンドルは他の辺へ画面6px以内で吸着し、Alt相当の解除とUndo/Redoができる（%iEMU/px）", (scale) => {
  const editor = setup();
  const before = editor.deck;
  // 相手の縦辺はx=3200000。外接矩形の端や中央ではない。
  const target = 3200000;
  const drag = () =>
    dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 3000000 / scale, y: 2000000 / scale },
      emuPerPixel: scale,
      snap: true,
    });
  const point = { x: (target + 5 * scale) / scale, y: 2000000 / scale };
  const preview = drag().preview(point)!;
  const shape = preview.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape.frame.x + shapeAdjustmentHandles(shape)[0]!.x).toBe(target);
  expect(preview.guides).toContainEqual({ axis: "x", position: target });
  expect(lineEndpoints(shape)).toEqual(lineEndpoints(before.slides[0]!.elements[0] as ShapeElement));
  const free = drag().preview(point, { snap: false })!.deck.slides[0]!.elements[0] as ShapeElement;
  expect(free.frame.x + shapeAdjustmentHandles(free)[0]!.x).toBe(target + 5 * scale);
  expect(drag().commit(point)?.ok).toBe(true);
  const after = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(editor.deck).toEqual(after);
});
it("端点の軸にも吸着し、候補がなければグリッドへ寄せる", () => {
  const editor = setup();
  const drag = () =>
    dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 300, y: 200 },
      emuPerPixel: 10000,
      snap: true,
      gridSpacing: 100000,
    });
  const p = drag().preview({ x: 103, y: 200 })!;
  const shape = p.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape.frame.x + shapeAdjustmentHandles(shape)[0]!.x).toBe(1000000);
  expect(p.guides).toContainEqual({ axis: "x", position: 1000000 });
});

it.each(["bentConnector3", "bentConnector4", "bentConnector5"] as const)(
  "%sの各辺を平行方向へ引くと向きが変わり、端点とUndo/Redoを保つ",
  (geometry) => {
    const deck = createEmptyDeck();
    const original = createShape("c", geometry, createFrame(1000000, 1000000, 4000000, 2000000));
    deck.slides.push(createSlide("s", [original]));
    for (const h of shapeAdjustmentHandles(original)) {
      const editor = new Editor(deck);
      const start = { x: (original.frame.x + h.x) / 10000, y: (original.frame.y + h.y) / 10000 };
      const delta = h.controls[0]!.axis === "x" ? { x: 0, y: 50 } : { x: 50, y: 0 };
      const drag = dragWithAdjustments({
        editor,
        elementIds: ["c"],
        handle: { kind: "adjust", index: h.index },
        start,
        emuPerPixel: 10000,
      });
      const point = { x: start.x + delta.x, y: start.y + delta.y };
      expect(drag.commit(point)?.ok).toBe(true);
      const changed = editor.deck.slides[0]!.elements[0] as ShapeElement;
      expect(changed.frame.rot).toBe(5400000);
      expect(lineEndpoints(changed)).toEqual(lineEndpoints(original));
      const path = connectorPathPoints(changed);
      const a = path[h.index + 1]!,
        b = path[h.index + 2]!;
      const axis = delta.x ? "x" : "y";
      expect(a[axis]).toBeCloseTo(point[axis] * 10000, 0);
      expect(b[axis]).toBeCloseTo(point[axis] * 10000, 0);
      const saved = editor.deck;
      editor.undo();
      expect(editor.deck).toEqual(deck);
      editor.redo();
      expect(editor.deck).toEqual(saved);
    }
  },
);
it("初動で決めた方向は途中で揺れず、取消は文書を変えない", () => {
  const editor = setup(),
    before = editor.deck;
  const drag = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "adjust", index: 0 },
    start: { x: 300, y: 200 },
    emuPerPixel: 10000,
  });
  expect((drag.preview({ x: 320, y: 201 })!.deck.slides[0]!.elements[0] as ShapeElement).frame.rot).toBe(0);
  expect((drag.preview({ x: 321, y: 300 })!.deck.slides[0]!.elements[0] as ShapeElement).frame.rot).toBe(0);
  drag.cancel();
  expect(editor.deck).toEqual(before);
});
it("向きを変えた後も端点の移動と接続先への追従で経路の向きを保つ", () => {
  const editor = setup();
  const drag = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "adjust", index: 0 },
    start: { x: 300, y: 200 },
    emuPerPixel: 10000,
  });
  expect(drag.commit({ x: 300, y: 250 })?.ok).toBe(true);
  const operations = moveLineEnd(editor.deck, "c", "end", { x: 6000000, y: 5000000 }, null);
  expect(editor.transact({ operations }).ok).toBe(true);
  const changed = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(changed.frame.rot).toBe(5400000);
  expect(lineEndpoints(changed)).toEqual({ start: { x: 1000000, y: 1000000 }, end: { x: 6000000, y: 5000000 } });
  expect(
    editor.transact({
      operations: [
        {
          type: "insertElement",
          slideId: "s",
          parentId: null,
          index: 2,
          element: createShape("target", "rect", createFrame(6000000, 4000000, 1000000, 2000000)),
        },
      ],
    }).ok,
  ).toBe(true);
  expect(editor.transact({ operations: moveLineEnd(editor.deck, "c", "end", { x: 6000000, y: 5000000 }) }).ok).toBe(true);
  expect((editor.deck.slides[0]!.elements[0] as ShapeElement).connections?.end?.elementId).toBe("target");
  expect(editor.transact({ operations: moveBy(editor.deck, ["target"], 500000, 500000) }).ok).toBe(true);
  const followed = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(followed.frame.rot).toBe(5400000);
  expect(lineEndpoints(followed).end).toEqual({ x: 6500000, y: 5500000 });
});

it("吸着範囲外では自由に動かせ、候補がない場合だけグリッドへ寄せる", () => {
  const editor = setup();
  const drag = (gridSpacing?: number) =>
    dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 300, y: 200 },
      emuPerPixel: 10000,
      snap: true,
      ...(gridSpacing === undefined ? {} : { gridSpacing }),
    });
  const free = drag().preview({ x: 327, y: 200 })!;
  expect(connectorPathPoints(free.deck.slides[0]!.elements[0] as ShapeElement)[1]!.x).toBe(3270000);
  expect(free.guides).toEqual([]);
  const grid = drag(100000).preview({ x: 351, y: 200 })!;
  expect(connectorPathPoints(grid.deck.slides[0]!.elements[0] as ShapeElement)[1]!.x).toBe(3496000);
});
it("向き変更後の横辺も図形の辺へ吸着し、Altで解除できる", () => {
  const editor = setup();
  expect(
    editor.transact({
      operations: [
        {
          type: "insertElement",
          slideId: "s",
          parentId: null,
          index: 2,
          element: createShape("target", "rect", createFrame(7000000, 2500000, 1000000, 1000000)),
        },
      ],
    }).ok,
  ).toBe(true);
  const drag = () =>
    dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 300, y: 200 },
      emuPerPixel: 10000,
      snap: true,
    });
  const snapped = drag().preview({ x: 300, y: 254 })!;
  expect(connectorPathPoints(snapped.deck.slides[0]!.elements[0] as ShapeElement)[1]!.y).toBeCloseTo(2500000, 0);
  expect(snapped.guides).toContainEqual({ axis: "y", position: 2500000 });
  const free = drag().preview({ x: 300, y: 254 }, { snap: false })!;
  expect(connectorPathPoints(free.deck.slides[0]!.elements[0] as ShapeElement)[1]!.y).toBeCloseTo(2540000, 0);
});
it("反転・回転のある経路で操作を繰り返してもUndo/Redoが全文書を復元する", () => {
  const editor = setup(4000001),
    initial = editor.deck;
  let seed = 17;
  const random = () => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return seed / 4294967296;
  };
  const snapshots = [initial];
  for (let i = 0; i < 32; i++) {
    const shape = editor.deck.slides[0]!.elements[0] as ShapeElement;
    const ps = connectorPathPoints(shape),
      a = ps[1]!,
      b = ps[2]!;
    const start = { x: (a.x + b.x) / 20000, y: (a.y + b.y) / 20000 };
    const point = { x: start.x + (random() - 0.5) * 200, y: start.y + (random() - 0.5) * 200 };
    const drag = dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start,
      emuPerPixel: 10000,
      snap: true,
    });
    expect(drag.commit(point)?.ok).toBe(true);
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

it.each(["vertical", "horizontal"])("%sに潰れた折れ線を引き出し、逆側にも動かせる", (direction) => {
  const deck = createEmptyDeck();
  const vertical = direction === "vertical";
  const original = createShape("c", "bentConnector3", createFrame(1000000, 1000000, vertical ? 0 : 4000000, vertical ? 3000000 : 0));
  deck.slides.push(createSlide("s", [original]));
  const editor = new Editor(deck);
  const start = vertical ? { x: 100, y: 250 } : { x: 300, y: 100 };
  const drag = dragWithAdjustments({ editor, elementIds: ["c"], handle: { kind: "adjust", index: 0 }, start, emuPerPixel: 10000 });
  const point = { x: start.x + (vertical ? 60 : 0), y: start.y + (vertical ? 0 : 60) };
  expect(drag.commit(point, { snap: false })?.ok).toBe(true);
  const shape = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape.connectorPath).toBeDefined();
  expect(lineEndpoints(shape)).toEqual(lineEndpoints(original));
  const ps = connectorPathPoints(shape),
    normal = vertical ? "x" : "y";
  expect(ps[1]![normal]).toBeCloseTo(point[normal] * 10000, 0);
  const again = dragWithAdjustments({ editor, elementIds: ["c"], handle: { kind: "adjust", index: 0 }, start: point, emuPerPixel: 10000 });
  const opposite = { ...point, [normal]: start[normal] - 60 };
  expect(again.commit(opposite, { snap: false })?.ok).toBe(true);
  const moved = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(connectorPathPoints(moved)[1]![normal]).toBeCloseTo(opposite[normal] * 10000, 0);
  expect(lineEndpoints(moved)).toEqual(lineEndpoints(original));
});
it("Shiftで増やす迂回はプレビューと確定が一致し、端点を動かさない", () => {
  const editor = setup(),
    before = editor.deck;
  const drag = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "adjust", index: 0 },
    start: { x: 300, y: 200 },
    emuPerPixel: 10000,
  });
  const preview = drag.preview({ x: 360, y: 200 }, { snap: false, constrain: true })!;
  expect(editor.deck).toEqual(before);
  expect(connectorPathPoints(preview.deck.slides[0]!.elements[0] as ShapeElement)).toHaveLength(8);
  expect(drag.commit({ x: 360, y: 200 }, { snap: false, constrain: true })?.ok).toBe(true);
  expect(editor.deck).toEqual(preview.deck);
  expect(lineEndpoints(editor.deck.slides[0]!.elements[0] as ShapeElement)).toEqual(
    lineEndpoints(before.slides[0]!.elements[0] as ShapeElement),
  );
});

it("追加した迂回の向きも変更でき、端点と折れ点数を保つ", () => {
  const editor = setup();
  const first = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "adjust", index: 0 },
    start: { x: 300, y: 200 },
    emuPerPixel: 10000,
  });
  expect(first.commit({ x: 360, y: 200 }, { snap: false, constrain: true })?.ok).toBe(true);
  const before = editor.deck.slides[0]!.elements[0] as ShapeElement,
    points = connectorPathPoints(before);
  const start = { x: (points[1]!.x + points[2]!.x) / 20000, y: (points[1]!.y + points[2]!.y) / 20000 };
  const drag = dragWithAdjustments({ editor, elementIds: ["c"], handle: { kind: "adjust", index: 0 }, start, emuPerPixel: 10000 });
  const result = drag.commit({ x: start.x, y: start.y + 50 }, { snap: false });
  expect(result?.ok, JSON.stringify(result)).toBe(true);
  const after = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(after.connectorPath!.axis).not.toBe(before.connectorPath!.axis);
  expect(lineEndpoints(after)).toEqual(lineEndpoints(before));
  expect(connectorPathPoints(after)).toHaveLength(points.length);
});

it.each([0, 10800000])("回転角%iのグループ内にある実線分へ吸着する", (rot) => {
  const deck = createEmptyDeck();
  const c = createShape("c", "bentConnector3", createFrame(1000000, 1000000, 4000000, 2000000));
  const other = createShape("other", "bentConnector3", createFrame(2000000, 4000000, 4000000, 2000000), { adjustments: { adj1: 30000 } });
  deck.slides.push(createSlide("s", [c, createGroup("g", [other], { rot })]));
  const editor = new Editor(deck),
    target = rot ? 4800000 : 3200000;
  const drag = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "adjust", index: 0 },
    start: { x: 300, y: 200 },
    emuPerPixel: 10000,
    snap: true,
  });
  const preview = drag.preview({ x: target / 10000 + 4, y: 200 })!;
  expect(connectorPathPoints(locateElement(preview.deck, "c")!.element as ShapeElement)[1]!.x).toBe(target);
  expect(preview.guides).toContainEqual({ axis: "x", position: target });
});
it("グループ内のハンドルへのスライド座標の入力を逆変換し、辺へ吸着する", () => {
  const deck = createEmptyDeck();
  const c = createShape("c", "bentConnector3", createFrame(1000000, 1000000, 4000000, 2000000));
  const other = createShape("other", "bentConnector3", createFrame(2000000, 4000000, 4000000, 2000000), { adjustments: { adj1: 30000 } });
  deck.slides.push(createSlide("s", [createGroup("g", [c, other], { rot: 5400000 })]));
  const editor = new Editor(deck);
  const drag = () =>
    dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 500, y: 300 },
      emuPerPixel: 10000,
      snap: true,
    });
  const preview = drag().preview({ x: 500, y: 324 })!;
  const changed = locateElement(preview.deck, "c")!.element as ShapeElement;
  expect(changed.frame).toEqual(c.frame);
  expect(connectorPathPoints(changed)[1]!.x).toBe(3200000);
  expect(preview.guides).toContainEqual({ axis: "y", position: 3200000 });
  expect(
    connectorPathPoints(locateElement(drag().preview({ x: 500, y: 324 }, { snap: false })!.deck, "c")!.element as ShapeElement)[1]!.x,
  ).toBe(3240000);
  expect(drag().commit({ x: 500, y: 324 })?.ok).toBe(true);
  const after = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(deck);
  editor.redo();
  expect(editor.deck).toEqual(after);
});

it.each([5000, 20000])("入れ子の回転・反転でも画面上の距離で吸着し、Altで解除する（%iEMU/px）", (scale) => {
  const deck = createEmptyDeck();
  const c = createShape("c", "bentConnector3", createFrame(1000000, 1000000, 4000000, 2000000));
  const other = createShape("other", "bentConnector3", createFrame(2000000, 4000000, 4000000, 2000000), { adjustments: { adj1: 30000 } });
  deck.slides.push(
    createSlide("s", [
      createGroup("outer", [createGroup("inner", [c, other], { rot: 5400000, flipH: true })], { rot: 10800000, flipV: true }),
    ]),
  );
  const editor = new Editor(deck);
  // 内側は(x,y)→(7m−y,7m−x)、外側は(x,y)→(7m−x,y)。
  const drag = () =>
    dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 2000000 / scale, y: 4000000 / scale },
      emuPerPixel: scale,
      snap: true,
    });
  const point = { x: 2000000 / scale, y: 3800000 / scale - 4 };
  const snapped = drag().preview(point)!;
  expect(connectorPathPoints(locateElement(snapped.deck, "c")!.element as ShapeElement)[1]!.x).toBe(3200000);
  expect(snapped.guides).toContainEqual({ axis: "y", position: 3800000 });
  const free = drag().preview(point, { snap: false })!;
  expect(connectorPathPoints(locateElement(free.deck, "c")!.element as ShapeElement)[1]!.x).toBe(3200000 + 4 * scale);
});

it("子の辺だけでなく、グループ全体の中央への吸着も保つ", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("c", "bentConnector3", createFrame(1000000, 1000000, 4000000, 2000000)),
      createGroup("g", [
        createShape("a", "rect", createFrame(2000000, 4000000, 1000000, 1000000)),
        createShape("b", "rect", createFrame(6000000, 4000000, 1000000, 1000000)),
      ]),
    ]),
  );
  const editor = new Editor(deck),
    drag = dragWithAdjustments({
      editor,
      elementIds: ["c"],
      handle: { kind: "adjust", index: 0 },
      start: { x: 300, y: 200 },
      emuPerPixel: 10000,
      snap: true,
    });
  const preview = drag.preview({ x: 454, y: 200 })!;
  expect(connectorPathPoints(locateElement(preview.deck, "c")!.element as ShapeElement)[1]!.x).toBe(4500000);
  expect(preview.guides).toContainEqual({ axis: "x", position: 4500000 });
});

it.each([0, 1])("keeps the ends when a detour of segment %i goes back to the automatic route, and undoes that", (segment) => {
  const deck = createEmptyDeck();
  const original = createShape("c", "bentConnector2", { ...createFrame(1000000, 2000000, 4000000, 3000000), rot: 5400000, flipV: true });
  deck.slides.push(createSlide("s", [original]));
  const editor = new Editor(deck);
  const drag = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "segment", index: segment },
    start: { x: 0, y: 0 },
    emuPerPixel: 10000,
  });
  const pointer = segment === 0 ? { x: 45, y: 0 } : { x: 0, y: 45 };
  const preview = drag.preview(pointer)!.deck;
  expect(drag.commit(pointer)?.ok).toBe(true);
  const changed = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(editor.deck).toEqual(preview);
  expect(connectorPathPoints(changed)).toHaveLength(7);
  expect(lineEndpoints(changed)).toEqual(lineEndpoints(original));
  expect(editor.transact({ operations: resetConnectorRoute(changed) }).ok).toBe(true);
  const reset = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(reset.routing).toBe("auto");
  expect(connectorPathPoints(reset)).toHaveLength(3);
  expect(lineEndpoints(reset)).toEqual(lineEndpoints(original));
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(preview);
});

it("takes the way from the bottom to the left edge again when a connected elbow goes back to the automatic route", () => {
  const deck = createEmptyDeck();
  const c = createShape(
    "c",
    "bentConnector2",
    { ...createFrame(1000000, 500000, 1500000, 2500000), rot: 5400000, flipV: true },
    { connections: { start: { elementId: "a", side: "bottom" }, end: { elementId: "b", side: "left" } } },
  );
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
      c,
    ]),
  );
  const editor = new Editor(deck);
  const drag = dragWithAdjustments({
    editor,
    elementIds: ["c"],
    handle: { kind: "segment", index: 0 },
    start: { x: 0, y: 0 },
    emuPerPixel: 10000,
  });
  expect(drag.commit({ x: 45, y: 0 })?.ok).toBe(true);
  expect(editor.transact({ operations: resetConnectorRoute(editor.deck.slides[0]!.elements[2] as ShapeElement) }).ok).toBe(true);
  const reset = editor.deck.slides[0]!.elements[2] as ShapeElement;
  expect(reset).toMatchObject({ routing: "auto", connections: c.connections });
  expect(connectorPathPoints(reset)).toEqual(connectorPathPoints(c));
});

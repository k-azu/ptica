import { moveShapeAdjustment } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  Editor,
  fitTableRows,
  mergeTableCells,
  type TableElement,
} from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { type DragLabels, DragSession, type HandleId, neighborCell, tableSelectionRange } from "./index.ts";

const dragLabels: DragLabels = {
  move: "Move",
  copy: "Copy",
  transform: "Transform",
  adjust: "Adjust the shape",
  detour: "Add a detour",
  bend: "Bend",
  resizeTable: "Resize the table",
};

function editor() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(100, 200, 3000, 2000), 2, 3)]));
  return new Editor(deck);
}
function session(e: Editor, handle?: HandleId) {
  return new DragSession({
    labels: dragLabels,
    editor: e,
    elementIds: ["t"],
    start: { x: 0, y: 0 },
    emuPerPixel: 10,
    ...(handle === undefined ? {} : { handle }),
  });
}
it("プレビューを文書に書かず、確定だけを一度のUndo/Redoにする", () => {
  const e = editor(),
    before = e.deck,
    drag = session(e);
  expect(drag.preview({ x: 2, y: 0 })?.moved).toBe(false);
  const preview = drag.preview({ x: 20, y: 10 })!.deck;
  expect(preview.slides[0]!.elements[0]!.frame.x).toBe(300);
  expect(e.deck).toBe(before);
  expect(e.canUndo).toBe(false);
  expect(drag.commit({ x: 20, y: 10 })?.ok).toBe(true);
  expect(e.deck).toEqual(preview);
  expect(drag.commit({ x: 40, y: 20 })).toBeNull();
  e.undo();
  expect(e.deck).toEqual(before);
  expect(e.canUndo).toBe(false);
  e.redo();
  expect(e.deck).toEqual(preview);
});
it("キャンセル・原点への復帰・外部編集後はドラッグを確定しない", () => {
  const e = editor(),
    before = e.deck;
  const cancelled = session(e);
  cancelled.preview({ x: 20, y: 10 });
  cancelled.cancel();
  expect(cancelled.commit({ x: 20, y: 10 })).toBeNull();
  const returned = session(e);
  returned.preview({ x: 20, y: 10 });
  expect(returned.commit({ x: 0, y: 0 })).toBeNull();
  expect(e.deck).toBe(before);
  const stale = session(e);
  e.transact({ operations: [{ type: "setElementProps", elementId: "t", props: { name: "別の編集" } }] });
  expect(stale.commit({ x: 20, y: 10 })).toBeNull();
  expect(e.deck.slides[0]!.elements[0]!.frame).toEqual(before.slides[0]!.elements[0]!.frame);
});
it("内側の罫線を変え、上辺のリサイズでは自動拡張後も下辺を固定する", () => {
  const e = editor();
  expect(session(e, { kind: "column", index: 0 }).commit({ x: 20, y: 0 })?.ok).toBe(true);
  expect((e.deck.slides[0]!.elements[0] as TableElement).columns.map((c) => c.width)).toEqual([1200, 1000, 1000]);
  const growing = new Editor(e.deck, {
    deriveOperations: (deck) =>
      fitTableRows(deck, "t", Object.fromEntries((deck.slides[0]!.elements[0] as TableElement).cells.map((c) => [c.id, 1500])), "grow"),
  });
  const before = growing.deck,
    drag = session(growing, { kind: "table", direction: "n" });
  const preview = drag.preview({ x: 0, y: 80 })!.deck;
  const frame = preview.slides[0]!.elements[0]!.frame;
  expect(frame.cy).toBe(3000);
  expect(frame.y + frame.cy).toBe(2200);
  expect(drag.commit({ x: 0, y: 80 })?.ok).toBe(true);
  expect(growing.deck).toEqual(preview);
  growing.undo();
  expect(growing.deck).toEqual(before);
});
it("rejects coordinates that are not numbers and a row that does not exist, and widens a range to merged cells", () => {
  const e = editor();
  expect(() => session(e).preview({ x: NaN, y: 0 })).toThrow(expect.objectContaining({ code: "invalid-drag" }));
  expect(() => session(e, { kind: "row", index: 8 }).commit({ x: 0, y: 10 })).toThrow(expect.objectContaining({ code: "invalid-drag" }));
  e.transact({ operations: mergeTableCells(e.deck, "t", { row: 0, column: 1, rowSpan: 2, columnSpan: 1 }) });
  const t = e.deck.slides[0]!.elements[0] as TableElement;
  expect(tableSelectionRange(t, "t.r0c0", "t.r0c2")).toEqual({ row: 0, column: 0, rowSpan: 2, columnSpan: 3 });
  expect(tableSelectionRange(t, "missing", "t.r0c2")).toBeUndefined();
  // Merged cells count as one, from every side, and nothing is past the edge.
  expect(neighborCell(t, "t.r0c0", 1, 0)).toBe("t.r0c1");
  expect(neighborCell(t, "t.r0c1", 1, 0)).toBe("t.r0c2");
  expect(neighborCell(t, "t.r1c2", -1, 0)).toBe("t.r0c1");
  expect(neighborCell(t, "t.r0c1", 0, 1)).toBeUndefined();
  expect(neighborCell(t, "t.r0c0", 0, 1)).toBe("t.r1c0");
  expect(neighborCell(t, "missing", 0, 1)).toBeUndefined();
});

it("回転・反転した図形の調整をプレビューし、確定だけを一度のUndoにする", async () => {
  const { createShape, shapeAdjustmentHandles } = await import("@ptica/extension-office/model");
  for (const rot of [0, 5400000, 1230000])
    for (const flipH of [false, true])
      for (const flipV of [false, true]) {
        const deck = createEmptyDeck(),
          shape = createShape("r", "roundRect", { ...createFrame(100, 200, 2000000, 1000000), rot, flipH, flipV });
        deck.slides.push(createSlide("s", [shape]));
        const e = new Editor(deck),
          rad = ((rot / 60000) * Math.PI) / 180,
          dx = (250000 - 166670) * (flipH ? -1 : 1),
          scale = 1000;
        const drag = new DragSession({
          labels: dragLabels,
          editor: e,
          elementIds: [shape.id],
          handle: { kind: "adjust", index: 0 },
          adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
          start: { x: 0, y: 0 },
          emuPerPixel: scale,
        });
        const point = { x: (dx * Math.cos(rad)) / scale, y: (dx * Math.sin(rad)) / scale };
        const preview = drag.preview(point)!;
        expect(e.deck).toEqual(deck);
        expect(preview.deck.slides[0]!.elements[0]).toMatchObject({ frame: shape.frame, adjustments: { adj: 25000 } });
        expect(drag.commit(point)?.ok).toBe(true);
        expect(e.undo()?.ok).toBe(true);
        expect(e.deck).toEqual(deck);
        expect(e.canUndo).toBe(false);
        e.redo();
        expect(e.deck).toEqual(preview.deck);
        const cancel = new DragSession({
          labels: dragLabels,
          editor: e,
          elementIds: [shape.id],
          handle: { kind: "adjust", index: 0 },
          adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
          start: { x: 0, y: 0 },
          emuPerPixel: scale,
        });
        cancel.preview({ x: 100, y: 100 });
        cancel.cancel();
        expect(cancel.commit({ x: 100, y: 100 })).toBeNull();
        expect(shapeAdjustmentHandles(e.deck.slides[0]!.elements[0] as typeof shape)[0]!.controls[0]!.value).toBe(25000);
      }
});
it("constrain は移動量の大きい方の軸に限り、固定した軸には吸着しない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(30, 1000, 3000, 2000), 2, 3)]));
  const e = new Editor(deck);
  const drag = new DragSession({ labels: dragLabels, editor: e, elementIds: ["t"], start: { x: 0, y: 0 }, emuPerPixel: 10, snap: true });
  const frame = (d: { deck: typeof deck } | null) => d!.deck.slides[0]!.elements[0]!.frame;
  // 固定しなければ左右はスライドの左端（0）へ吸着する。
  expect(frame(drag.preview({ x: 2, y: 30 }))).toMatchObject({ x: 0, y: 1300 });
  const locked = drag.preview({ x: 2, y: 30 }, { constrain: true })!;
  expect(frame(locked)).toMatchObject({ x: 30, y: 1300 });
  expect(locked.guides!.every((g) => g.axis === "y")).toBe(true);
  // 上下に動かすときは、動かす前の左右の中心に縦の線を示す。
  expect(locked.track).toEqual({ axis: "x", position: 1530 });
  expect(drag.preview({ x: 40, y: 3 }, { constrain: true })!.track).toEqual({ axis: "y", position: 2000 });
  expect(drag.preview({ x: 2, y: 30 })!.track).toBeUndefined();
  expect(frame(drag.preview({ x: 40, y: -10 }, { snap: false, constrain: true }))).toMatchObject({ x: 430, y: 1000 });
  expect(drag.commit({ x: 3, y: 50 }, { snap: false, constrain: true })?.ok).toBe(true);
  expect(e.deck.slides[0]!.elements[0]!.frame).toMatchObject({ x: 30, y: 1500 });
});

it("リサイズの吸着・解除・確定・Undo/Redoと表示倍率ごとの6pxを扱う", async () => {
  const { createShape } = await import("@ptica/extension-office/model");
  for (const scale of [5, 10, 20]) {
    const deck = createEmptyDeck();
    deck.slides = [
      createSlide("s", [
        createShape("a", "rect", createFrame(1000, 1000, 1000, 1000)),
        createShape("b", "rect", createFrame(3000, 4000, 1000, 1000)),
      ]),
    ];
    const e = new Editor(deck),
      before = e.deck;
    const drag = new DragSession({
      labels: dragLabels,
      editor: e,
      elementIds: ["a"],
      handle: { kind: "shape", direction: "e" },
      start: { x: 0, y: 0 },
      emuPerPixel: scale,
      snap: true,
    });
    const point = { x: 1000 / scale - 5, y: 0 };
    const preview = drag.preview(point)!;
    expect(preview.guides).toEqual([{ axis: "x", position: 3000 }]);
    expect(preview.deck.slides[0]!.elements[0]!.frame).toMatchObject({ x: 1000, y: 1000, cx: 2000, cy: 1000 });
    expect(e.deck).toBe(before);
    expect(e.canUndo).toBe(false);
    expect(drag.preview({ x: 1000 / scale - 7, y: 0 })!.guides).toEqual([]);
    const free = drag.preview(point, { snap: false })!;
    expect(free.guides).toEqual([]);
    expect(free.deck.slides[0]!.elements[0]!.frame.cx).toBe(2000 - 5 * scale);
    expect(drag.preview(point)!.deck).toEqual(preview.deck);
    expect(drag.commit(point)?.ok).toBe(true);
    expect(e.deck).toEqual(preview.deck);
    e.undo();
    expect(e.deck).toEqual(before);
    expect(e.canUndo).toBe(false);
    e.redo();
    expect(e.deck).toEqual(preview.deck);
  }
});

it("表の外枠の吸着と自動高さが衝突したら、届かないガイドを表示しない", async () => {
  const { createShape } = await import("@ptica/extension-office/model");
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTable("t", createFrame(1000, 1000, 3000, 2000), 2, 3),
      createShape("b", "rect", createFrame(5000, 1500, 1000, 1000)),
    ]),
  ];
  const e = new Editor(deck);
  const options = { elementIds: ["t"], start: { x: 0, y: 0 }, emuPerPixel: 10, snap: true };
  const horizontal = new DragSession({ labels: dragLabels, ...options, editor: e, handle: { kind: "table", direction: "e" } }).preview({
    x: 97,
    y: 0,
  })!;
  expect(horizontal.guides).toEqual([{ axis: "x", position: 5000 }]);
  expect(horizontal.deck.slides[0]!.elements[0]!.frame).toMatchObject({ x: 1000, cx: 4000 });
  const growing = new Editor(deck, {
    deriveOperations: (d) =>
      fitTableRows(d, "t", Object.fromEntries((d.slides[0]!.elements[0] as TableElement).cells.map((c) => [c.id, 1500])), "grow"),
  });
  const drag = new DragSession({ labels: dragLabels, ...options, editor: growing, handle: { kind: "table", direction: "n" } });
  const preview = drag.preview({ x: 0, y: 47 })!;
  expect(preview.deck.slides[0]!.elements[0]!.frame).toMatchObject({ y: 0, cy: 3000 });
  expect(preview.guides).toEqual([]);
  expect(drag.commit({ x: 0, y: 47 })?.ok).toBe(true);
  expect(growing.deck).toEqual(preview.deck);
});

it("画像とグループの吸着で縦横比・子の寸法を保ち、確定をUndoできる", async () => {
  const { createImage, createGroup, createShape } = await import("@ptica/extension-office/model");
  for (const kind of ["image", "group"] as const) {
    const deck = createEmptyDeck(),
      f = createFrame(1000, 1000, 2000, 1000);
    deck.assets = [{ id: "asset", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 2, pixelHeight: 1 }];
    const el = kind === "image" ? createImage("a", "asset", f) : createGroup("a", [createShape("child", "rect", f)]);
    deck.slides = [createSlide("s", [el, createShape("b", "rect", createFrame(4000, 5000, 1000, 1000))])];
    const e = new Editor(deck),
      before = e.deck;
    const drag = new DragSession({
      labels: dragLabels,
      editor: e,
      elementIds: ["a"],
      handle: { kind, direction: "se" },
      start: { x: 0, y: 0 },
      emuPerPixel: 10,
      snap: true,
    });
    const point = { x: 97, y: 48.5 };
    const preview = drag.preview(point)!;
    expect(preview.guides).toEqual([{ axis: "x", position: 4000 }]);
    const resized = preview.deck.slides[0]!.elements[0]!;
    expect(resized.frame).toMatchObject({ x: 1000, y: 1000, cx: 3000, cy: 1500 });
    if (resized.type === "group") expect(resized.children[0]!.frame).toEqual(resized.frame);
    expect(drag.commit(point)?.ok).toBe(true);
    expect(e.deck).toEqual(preview.deck);
    e.undo();
    expect(e.deck).toEqual(before);
  }
});

it("rejects out-of-range table axis handles and missing multi-selection elements with OperationError", async () => {
  const { createShape, createTable, OperationError } = await import("@ptica/extension-office/model");
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTable("tbl", createFrame(0, 0, 2000, 1000), 2, 2),
      createShape("box", "rect", createFrame(3000, 0, 1000, 1000)),
    ]),
  ];
  const editor = new Editor(deck);

  const badRow = new DragSession({
    labels: dragLabels,
    editor,
    elementIds: ["tbl"],
    handle: { kind: "row", index: 99 },
    start: { x: 0, y: 0 },
    emuPerPixel: 10,
  });
  expect(() => badRow.preview({ x: 0, y: 20 })).toThrow(OperationError);

  const missingSelection = () =>
    new DragSession({
      labels: dragLabels,
      editor,
      elementIds: ["box", "does-not-exist"],
      start: { x: 0, y: 0 },
      emuPerPixel: 10,
    });
  expect(missingSelection).toThrow(OperationError);
});

it("names each change in the history with the label for what the drag holds", async () => {
  const { createShape, shapeAdjustmentHandles } = await import("@ptica/extension-office/model");
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTable("t", createFrame(1000, 1000, 3000, 2000), 2, 3),
      createShape("r", "roundRect", createFrame(0, 4000, 2000000, 1000000)),
      createShape("c", "bentConnector3", createFrame(0, 2000000, 2000000, 1000000)),
    ]),
  );
  // Rows that grow back keep the height of the table, so a drag at its top edge moves that edge again.
  const e = new Editor(deck, {
    deriveOperations: (d) =>
      fitTableRows(d, "t", Object.fromEntries((d.slides[0]!.elements[0] as TableElement).cells.map((c) => [c.id, 1500])), "grow"),
  });
  const propose = vi.spyOn(e, "propose");
  const labels = (elementId: string, handle?: HandleId) => {
    propose.mockClear();
    new DragSession({
      labels: dragLabels,
      editor: e,
      adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
      elementIds: [elementId],
      start: { x: 0, y: 0 },
      emuPerPixel: 10,
      ...(handle ? { handle } : {}),
    }).preview({ x: 0, y: 47 });
    return propose.mock.calls.map(([input]) => input.label);
  };
  expect(labels("r")).toEqual(["Move"]);
  expect(labels("r", { kind: "shape", direction: "s" })).toEqual(["Transform"]);
  expect(labels("r", { kind: "adjust", index: 0 })).toEqual(["Adjust the shape"]);
  expect(labels("c", { kind: "segment", index: 0 })).toEqual(["Add a detour"]);
  expect(labels("t", { kind: "table", direction: "n" })).toEqual(["Transform", "Resize the table"]);
});

import { isLineGeometry, PRESET_NAMES } from "@ptica/core/engine";
import { lineEndpoints, moveShapeAdjustment, shapeAdjustmentHandles } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createLine, createShape, createSlide, Editor } from "@ptica/extension-office/model";
import { Window } from "happy-dom";
import { expect, it } from "vitest";
import { createHandles, type DragLabels, DragSession, formatHandle, type HandleLabels } from "./index.ts";

const labels: HandleLabels = {
  handle: formatHandle,
  adjustment: (index) => `Adjustment ${index + 1}`,
  point: (kind, number) => ({ name: `${kind} ${number}`, title: `Drag ${kind} ${number}` }),
  connectorAdjustment: (curved) => (curved ? "Drag to bend" : "Drag to move the segment"),
  connectorSegment: "Drag to add a detour",
  tableBorder: (axis, index) => ({ name: `${axis} ${index + 1}`, title: `${axis} ${index + 1}` }),
  moveTable: "Move the table",
  moveTextBox: "Move the text box",
};

const dragLabels: DragLabels = {
  move: "Move",
  copy: "Copy",
  transform: "Transform",
  adjust: "Adjust the shape",
  detour: "Add a detour",
  bend: "Bend",
  resizeTable: "Resize the table",
};

it.each(PRESET_NAMES.filter(isLineGeometry))("%s shows the connector handles of its geometry", (geometry) => {
  const window = new Window();
  const shape = { ...createLine("c", { x: 0, y: 0 }, { x: 1000, y: 1000 }), geometry };
  const handles = createHandles(window.document as unknown as Document, shape, {
    scale: 10,
    adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment },
    labels,
  });
  expect(handles.querySelectorAll('[data-handle^="line:"]')).toHaveLength(2);
  expect(handles.querySelector('[data-handle="rotate"]')).toBeNull();
  expect(handles.querySelector('[data-handle^="shape:"]')).toBeNull();
  expect(handles.querySelectorAll('[data-handle^="segment:"]')).toHaveLength(/^bentConnector[2-5]$/.test(geometry) ? 2 : 0);
  expect([...handles.children].every((el) => /^(line:|adjust:|segment:)/.test((el as HTMLElement).dataset.handle!))).toBe(true);
  if (geometry === "lineInv")
    expect((handles.querySelector('[data-handle="line:start"]') as HTMLElement).style.top).toMatch(/^calc\(100px - /);
});

it.each([5, 20])("倍率に応じた8pxの吸着・クリック位置のずれ・Alt解除・取消を扱う (%iEMU/px)", (scale) => {
  const deck = createEmptyDeck();
  const line = { ...createLine("c", { x: 2000, y: 2000 }, { x: 4000, y: 4000 }), geometry: "curvedConnector3" as const };
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 1000, 1000)), line]));
  const editor = new Editor(deck);
  // ハンドルの中央から2px外をつかんでも、その分だけ端点が飛ばない。
  const start = { x: 2000 / scale + 2, y: 2000 / scale + 2 };
  const point = { x: 1000 / scale + 2 + 7, y: 500 / scale + 2 };
  const session = () =>
    new DragSession({ labels: dragLabels, editor, elementIds: ["c"], handle: { kind: "line", end: "start" }, start, emuPerPixel: scale });
  const drag = session(),
    preview = drag.preview(point)!;
  const result = preview.deck.slides[0]!.elements[1] as typeof line;
  expect(lineEndpoints(result)).toEqual({ start: { x: 1000, y: 500 }, end: { x: 4000, y: 4000 } });
  expect(result.connections?.start).toEqual({ elementId: "a", side: "right" });
  expect(editor.deck).toEqual(deck);
  drag.cancel();
  expect(drag.commit(point)).toBeNull();
  expect(editor.canUndo).toBe(false);
  expect(session().commit(point)?.ok).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(deck);
  const free = session().preview({ x: 1000 / scale + 2, y: 500 / scale + 2 }, { snap: false })!.deck.slides[0]!.elements[1] as typeof line;
  expect(lineEndpoints(free).start).toEqual({ x: 1000, y: 500 });
  expect(free.connections).toBeUndefined();
});

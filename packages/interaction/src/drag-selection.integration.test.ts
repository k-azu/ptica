// Drags of several elements as one, of the children of groups, and with the keys held.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  createTable,
  type Deck,
  Editor,
  type GroupElement,
  locateElement,
  type SlideElement,
  slideSpace,
  validateDeck,
  visualBounds,
} from "@ptica/core/engine";
import { expect, it } from "vitest";
import { type DragLabels, DragSession, type HandleId } from "./index.ts";

const labels: DragLabels = {
  move: "Move",
  copy: "Copy",
  transform: "Transform",
  adjust: "Adjust",
  detour: "Detour",
  bend: "Bend",
  resizeTable: "Resize the table",
};
const SCALE = 1000;
/** A rectangle placed in pixels. */
const rect = (id: string, x: number, y: number, w: number, h: number) =>
  createShape(id, "rect", createFrame(x * SCALE, y * SCALE, w * SCALE, h * SCALE));
function editorOf(...elements: SlideElement[]): Editor {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  return new Editor(deck);
}
const drag = (editor: Editor, elementIds: string[], start: [number, number], handle?: HandleId, snap = false) =>
  new DragSession({
    labels,
    editor,
    elementIds,
    start: { x: start[0], y: start[1] },
    emuPerPixel: SCALE,
    snap,
    ...(handle ? { handle } : {}),
  });
/** The box of an element as it looks on the slide, in pixels. */
const box = (deck: Deck, id: string) => {
  const { x, y, cx, cy } = visualBounds(locateElement(slideSpace(deck, [id]).deck, id)!.element);
  return [x, y, cx, cy].map((n) => Math.round(n / SCALE));
};
const frame = (deck: Deck, id: string) => locateElement(deck, id)!.element.frame;
const turned = (group: GroupElement, rot: number): GroupElement => ({ ...group, frame: { ...group.frame, rot } });

it("scales several elements from a corner, and turns them around their center, in one undo step each", () => {
  const editor = editorOf(rect("a", 100, 100, 100, 100), rect("b", 300, 200, 100, 100), rect("c", 700, 100, 50, 50));
  const before = editor.deck;
  const scale = drag(editor, ["a", "b"], [400, 300], { kind: "group", direction: "se" });
  // The box around both is 300 by 200. The displacement along its diagonal makes it half as large again.
  const preview = scale.preview({ x: 550, y: 400 })!;
  expect([box(preview.deck, "a"), box(preview.deck, "b"), box(preview.deck, "c")]).toEqual([
    [100, 100, 150, 150],
    [400, 250, 150, 150],
    [700, 100, 50, 50],
  ]);
  expect(preview.value).toEqual({ kind: "size", cx: 450 * SCALE, cy: 300 * SCALE });
  expect(editor.deck).toBe(before);
  expect(scale.commit({ x: 550, y: 400 })?.ok).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(before);
  expect(editor.canUndo).toBe(false);

  const turn = drag(editor, ["a", "b"], [250, 80], { kind: "rotate" });
  const quarter = turn.preview({ x: 370, y: 200 })!;
  expect([box(quarter.deck, "a"), box(quarter.deck, "b")]).toEqual([
    [250, 50, 100, 100],
    [150, 250, 100, 100],
  ]);
  expect([quarter.value, quarter.frame]).toEqual([
    { kind: "angle", rot: 5400000 },
    { ...createFrame(100 * SCALE, 100 * SCALE, 300 * SCALE, 200 * SCALE), rot: 5400000 },
  ]);
  // The other way, the angle that they turned is negative.
  expect(turn.preview({ x: 130, y: 200 })!.value).toEqual({ kind: "angle", rot: -5400000 });
  expect(turn.commit({ x: 370, y: 200 })?.ok).toBe(true);
  expect(frame(editor.deck, "a").rot).toBe(5400000);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("moves, resizes and turns a child of a turned group as it looks on the slide, and keeps its siblings", () => {
  for (const rot of [0, 5400000, 2700000]) {
    const editor = editorOf(turned(createGroup("g", [rect("a", 200, 200, 100, 50), rect("b", 400, 300, 100, 100)]), rot));
    const before = editor.deck;
    const [x, y, w, h] = box(before, "a") as [number, number, number, number];
    const still = box(before, "b");
    const move = drag(editor, ["a"], [x, y]);
    expect(move.preview({ x: x + 40, y: y - 30 })).toMatchObject({ offset: { x: 40 * SCALE, y: -30 * SCALE } });
    expect(move.commit({ x: x + 40, y: y - 30 })?.ok).toBe(true);
    expect(validateDeck(editor.deck)).toEqual([]);
    expect([box(editor.deck, "a"), box(editor.deck, "b")]).toEqual([[x + 40, y - 30, w, h], still]);
    editor.undo();
    expect(editor.deck).toEqual(before);

    // A handle follows the pointer along the axes of the child, which are those of the group.
    const angle = (rot / 60000 / 180) * Math.PI;
    const resize = drag(editor, ["a"], [0, 0], { kind: "shape", direction: "e" });
    const to = { x: 60 * Math.cos(angle), y: 60 * Math.sin(angle) };
    const wider = resize.preview(to)!;
    expect(Math.round(frame(wider.deck, "a").cx / SCALE)).toBe(160);
    expect(box(wider.deck, "b")).toEqual(still);
    // The opposite edge stays.
    expect([Math.round(frame(wider.deck, "a").x / SCALE), Math.round(frame(wider.deck, "a").y / SCALE)]).toEqual([200, 200]);

    const turn = drag(editor, ["a"], [x + w / 2, y + h / 2 - 100], { kind: "rotate" });
    const upright = turn.preview({ x: x + w / 2 + 100, y: y + h / 2 })!;
    expect(Math.round(frame(upright.deck, "a").rot / 60000)).toBe(90);
    // On the slide the child is turned by the group as well, and that is the angle to tell.
    expect(upright.value?.kind === "angle" && Math.round(upright.value.rot / 60000)).toBe(90 + rot / 60000);
  }
});

it("holds a turn to steps of 15 degrees and a resize to the ratio with Shift", () => {
  const editor = editorOf(
    { ...rect("a", 100, 100, 200, 100), frame: { ...rect("a", 100, 100, 200, 100).frame, rot: 600000 } },
    rect("b", 500, 100, 100, 50),
  );
  const at = (degrees: number) => ({
    x: 200 + 100 * Math.sin((degrees * Math.PI) / 180),
    y: 150 - 100 * Math.cos((degrees * Math.PI) / 180),
  });
  const turn = drag(editor, ["a"], [200, 50], { kind: "rotate" });
  // The element is at 10 degrees, so its angle is a multiple of 15, not the turn.
  expect(turn.preview(at(22), { constrain: true })!.value).toEqual({ kind: "angle", rot: 30 * 60000 });
  expect(turn.preview(at(22))!.value).toMatchObject({ kind: "angle" });
  expect(frame(turn.preview(at(22))!.deck, "a").rot).toBeCloseTo(32 * 60000, -2);

  const resize = (direction: "e" | "se", to: [number, number], constrain: boolean) => {
    const { cx, cy, x, y } = frame(
      drag(editor, ["b"], [0, 0], { kind: "shape", direction }).preview({ x: to[0], y: to[1] }, { constrain })!.deck,
      "b",
    );
    return [x, y, cx, cy].map((n) => Math.round(n / SCALE));
  };
  expect(resize("se", [100, 0], false)).toEqual([500, 100, 200, 50]);
  expect(resize("se", [100, 50], true)).toEqual([500, 100, 200, 100]);
  expect(resize("e", [100, 0], true)).toEqual([500, 75, 200, 100]);
});

it("keeps the ratio of a table and the angle of a line with Shift", () => {
  const line = createShape("l", "line", createFrame(100 * SCALE, 300 * SCALE, 100 * SCALE, 50 * SCALE));
  const editor = editorOf(createTable("t", createFrame(100 * SCALE, 100 * SCALE, 200 * SCALE, 100 * SCALE), 2, 2), line);
  const table = drag(editor, ["t"], [300, 200], { kind: "table", direction: "se" }).preview({ x: 400, y: 250 }, { constrain: true })!;
  expect([frame(table.deck, "t").cx / SCALE, frame(table.deck, "t").cy / SCALE]).toEqual([300, 150]);
  const end = drag(editor, ["l"], [200, 350], { kind: "line", end: "end" }).preview({ x: 300, y: 400 }, { constrain: true })!;
  expect(frame(end.deck, "l")).toMatchObject({ cx: 200 * SCALE, cy: 100 * SCALE });
  expect(end.value).toEqual({ kind: "position", x: 300 * SCALE, y: 400 * SCALE });
  // Beside the line, the end stays on it.
  const beside = drag(editor, ["l"], [200, 350], { kind: "line", end: "end" }).preview({ x: 240, y: 270 }, { constrain: true })!;
  expect(frame(beside.deck, "l").cx / frame(beside.deck, "l").cy).toBeCloseTo(2, 3);
});

it("places copies while Ctrl is held, and moves the originals once it is released", () => {
  const editor = editorOf(createGroup("g", [rect("a", 200, 200, 100, 100), rect("b", 400, 200, 100, 100)]), rect("c", 700, 200, 50, 50));
  const before = editor.deck;
  const session = drag(editor, ["a"], [200, 200]);
  const copying = session.preview({ x: 260, y: 200 }, { copy: true })!;
  const [copy] = copying.elementIds;
  expect([copy === "a", box(copying.deck, "a"), box(copying.deck, copy!), box(copying.base, copy!)]).toEqual([
    false,
    [200, 200, 100, 100],
    [260, 200, 100, 100],
    [200, 200, 100, 100],
  ]);
  // The copy keeps its id during the drag, and stays in the group.
  expect(session.preview({ x: 280, y: 200 }, { copy: true })!.elementIds).toEqual([copy]);
  expect(locateElement(copying.deck, copy!)!.parentId).toBe("g");
  const moving = session.preview({ x: 280, y: 200 })!;
  expect([moving.elementIds, box(moving.deck, "a"), locateElement(moving.deck, copy!)]).toEqual([["a"], [280, 200, 100, 100], undefined]);
  expect(session.commit({ x: 280, y: 200 }, { copy: true })?.ok).toBe(true);
  expect(session.copies).toEqual([copy]);
  editor.undo();
  expect(editor.deck).toEqual(before);
  expect(editor.canUndo).toBe(false);
  // A press with Ctrl that does not move places nothing.
  const click = drag(editor, ["a"], [200, 200]);
  expect(click.commit({ x: 201, y: 200 }, { copy: true })).toBeNull();
  expect(editor.deck).toEqual(before);
});

it("tells the position that the panel shows: the element's own, or that of the box around several", () => {
  const editor = editorOf(rect("a", 100, 100, 100, 100), rect("b", 300, 50, 100, 100));
  expect(drag(editor, ["a"], [0, 0]).preview({ x: 10, y: 20 })!.value).toEqual({ kind: "position", x: 110 * SCALE, y: 120 * SCALE });
  expect(drag(editor, ["a", "b"], [0, 0]).preview({ x: 10, y: 20 })!.value).toEqual({ kind: "position", x: 110 * SCALE, y: 70 * SCALE });
});

import {
  addShape,
  addTextBox,
  align,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  distribute,
  duplicateElements,
  duplicateSlide,
  Editor,
  groupElements,
  pasteElements,
  reorderElements,
  resizeGroup,
  resizeShape,
  rotateElement,
  type ShapeElement,
  snapMove,
  ungroupElements,
  validateDeck,
  visualBounds,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

it("表・画像・グループの複製でIDだけを作り直し、アセットと結合を保つ", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(
    createSlide("s", [
      createGroup("g", [
        createTable("t", createFrame(0, 0, 3000000, 2000000)),
        createImage("i", "asset", createFrame(0, 0, 1000000, 1000000)),
      ]),
    ]),
  );
  const editor = new Editor(deck),
    before = editor.deck;
  expect(editor.transact({ operations: duplicateSlide(editor.deck, "s") }).ok).toBe(true);
  expect(validateDeck(editor.deck)).toEqual([]);
  expect(editor.deck.assets).toHaveLength(1);
  expect(editor.deck.slides[1]!.elements[0]!.id).not.toBe("g");
  expect(editor.transact({ operations: duplicateElements(editor.deck, ["g", "t"]) }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements).toHaveLength(2);
  const after = editor.deck;
  editor.undo();
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  editor.redo();
  expect(editor.deck).toEqual(after);
});

it("文字・図形の挿入、回転後のリサイズ、重なり順をUndo/Redoする", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck),
    before = editor.deck;
  const apply = (operations: Parameters<Editor["transact"]>[0]["operations"]) => expect(editor.transact({ operations }).ok).toBe(true);
  apply(addTextBox(editor.deck, "s", "text", createFrame(0, 0, 3000000, 1000000), "文字"));
  apply(addShape(editor.deck, "s", "rect", createFrame(0, 0, 2000000, 1000000), "rect"));
  apply(rotateElement(editor.deck, "rect", 5400000));
  apply(resizeShape(editor.deck.slides[0]!.elements[1] as ShapeElement, "se", 500000, 250000));
  apply(reorderElements(editor.deck, ["text"], "front"));
  expect(editor.deck.slides[0]!.elements.at(-1)!.id).toBe("text");
  const after = editor.deck;
  while (editor.canUndo) editor.undo();
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) editor.redo();
  expect(editor.deck).toEqual(after);
});

it("図形の不正なリサイズ方向・非有限の座標を拒否する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck);
  editor.transact({ operations: addShape(deck, "s", "rect", createFrame(0, 0, 1000, 1000), "rect") });
  const shape = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(() => resizeShape(shape, "unknown", 1, 2)).toThrow(expect.objectContaining({ code: "invalid-resize" }));
  expect(() => resizeShape(shape, "se", NaN, 2)).toThrow(expect.objectContaining({ code: "invalid-resize" }));
});

it("表と入れ子のグループを比例拡大し、文字とUndo/Redoを保つ", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createGroup("g", [
        createTable("t", createFrame(100, 200, 3000000, 2000000)),
        createGroup("inner", [createTextBox("text", createFrame(100, 200, 1000000, 1000000), createTextBody([]))]),
      ]),
    ]),
  );
  const editor = new Editor(deck),
    before = editor.deck,
    f = deck.slides[0]!.elements[0]!.frame;
  expect(editor.transact({ operations: resizeGroup(editor.deck, "g", "se", f.cx, f.cy) }).ok).toBe(true);
  const after = editor.deck;
  expect(validateDeck(after)).toEqual([]);
  const g = after.slides[0]!.elements[0]!;
  expect(g.frame.cx).toBe(2 * f.cx);
  if (g.type !== "group" || g.children[0]!.type !== "table") throw new Error("Table not found.");
  expect(g.children[0]!.columns.map((c) => c.width)).toEqual([2000000, 2000000, 2000000]);
  expect(g.children[0]!.cells[0]!.text.paragraphs[0]!.endStyle.size).toBe(3600);
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(editor.deck).toEqual(after);
  expect(() => resizeGroup(editor.deck, "t", "se", 1, 1)).toThrow(expect.objectContaining({ code: "invalid-resize" }));
  expect(() => resizeGroup(editor.deck, "g", "se", NaN, 1)).toThrow(expect.objectContaining({ code: "invalid-resize" }));
});

it("回転・反転したグループでも固定した対角と子の比率を保つ", () => {
  const d = createEmptyDeck();
  const group = createGroup("g", [createShape("s", "rect", createFrame(1000000, 1000000, 2000000, 1000000))]);
  group.frame.rot = 5400000;
  group.frame.flipH = true;
  d.slides.push(createSlide("slide", [group]));
  const e = new Editor(d),
    before = e.deck,
    b = visualBounds(group);
  expect(e.transact({ operations: resizeGroup(e.deck, "g", "se", group.frame.cx, group.frame.cy) }).ok).toBe(true);
  const next = e.deck.slides[0]!.elements[0]!,
    a = visualBounds(next);
  expect(a.cx).toBe(b.cx * 2);
  expect(a.cy).toBe(b.cy * 2);
  expect(next.frame.rot).toBe(group.frame.rot);
  expect(next.frame.flipH).toBe(true);
  e.undo();
  expect(e.deck).toEqual(before);
});

it("複数選択を一体として近い辺へ寄せ、閾値の外と別スライドを扱う", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(100, 100, 100, 100)),
      createShape("b", "rect", createFrame(250, 100, 100, 100)),
      createShape("c", "rect", createFrame(500, 500, 100, 100)),
    ]),
  );
  const snap = snapMove(deck, ["a", "b"], 147, 397, 5);
  expect(snap).toEqual({
    dx: 150,
    dy: 400,
    guides: [
      { axis: "x", position: 500 },
      { axis: "y", position: 500 },
    ],
    gaps: [],
  });
  expect(snapMove(deck, ["a"], 17, 17, 2)).toEqual({ dx: 17, dy: 17, guides: [], gaps: [] });
  deck.slides.push(createSlide("other", [createShape("d", "rect", createFrame(0, 0, 100, 100))]));
  expect(() => snapMove(deck, ["a", "d"], 0, 0, 5)).toThrow(expect.objectContaining({ code: "invalid-target" }));
});
it("整列と等間隔配置は両端を保ち、スライド中央への整列をUndoできる", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide(
      "s",
      [0, 160, 500].map((x, i) => createShape(`e${i}`, "rect", createFrame(x, i * 30, 100, 100))),
    ),
  );
  const editor = new Editor(deck);
  expect(editor.transact({ operations: distribute(editor.deck, ["e0", "e1", "e2"], "horizontal") }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements.map((e) => e.frame.x)).toEqual([0, 250, 500]);
  const before = editor.deck;
  expect(editor.transact({ operations: align(before, ["e0"], "center", { x: 0, y: 0, ...deck.slideSize }) }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]!.frame.x).toBe(Math.round((deck.slideSize.cx - 100) / 2));
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("グループ化と回転後の解除は見た目を保ち、Undo/Redoで構造も戻る", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 2000000)),
      createShape("b", "ellipse", createFrame(2000000, 1000000, 1000000, 1000000)),
    ]),
  );
  const e = new Editor(deck);
  expect(e.transact({ operations: groupElements(e.deck, ["b", "a"], "g") }).ok).toBe(true);
  const group = e.deck.slides[0]!.elements[0]!;
  e.transact({
    operations: [{ type: "setElementProps", elementId: "g", props: { frame: { ...group.frame, rot: 1800000, flipH: true } } }],
  });
  const before = e.deck,
    bounds = visualBounds(before.slides[0]!.elements[0]!);
  expect(e.transact({ operations: ungroupElements(e.deck, ["g"]) }).ok).toBe(true);
  const after = e.deck;
  const result = visualBounds(createGroup("temporary", after.slides[0]!.elements));
  for (const k of ["x", "y", "cx", "cy"] as const) expect(Math.abs(result[k] - bounds[k])).toBeLessThanOrEqual(1);
  e.undo();
  expect(e.deck).toEqual(before);
  e.redo();
  expect(e.deck).toEqual(after);
});
it("gives an image and the cells of a table from another document new IDs, and keeps their colors under another theme", () => {
  const source = createEmptyDeck();
  source.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  source.slides.push(
    createSlide("s", [
      createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
      createImage("i", "asset", createFrame(0, 0, 1000000, 1000000)),
      createTable("t", createFrame(0, 0, 2000000, 2000000), 2, 2),
    ]),
  );
  const target = createEmptyDeck();
  target.theme.colors.accent1 = "FF0000";
  target.slides.push(createSlide("s", source.slides[0]!.elements.slice(0, 1)));
  const e = new Editor(target),
    before = e.deck;
  const copied = pasteElements(e.deck, "s", source, ["a", "i", "t"]);
  expect(e.transact({ operations: copied.operations }).ok).toBe(true);
  expect(validateDeck(e.deck)).toEqual([]);
  expect(Object.values(copied.assetIds)).toEqual(["asset"]);
  expect(e.deck.slides[0]!.elements[1]).toMatchObject({
    fill: { kind: "solid", color: { kind: "rgb", value: source.theme.colors.accent1 } },
  });
  const table = e.deck.slides[0]!.elements[3];
  expect(table?.type === "table" && table.cells.map(({ id }) => id.replace(/-copy-\w+$/, "-copy"))).toEqual([
    "t.r0c0-copy",
    "t.r0c1-copy",
    "t.r1c0-copy",
    "t.r1c1-copy",
  ]);
  e.undo();
  expect(e.deck).toEqual(before);
});

it("never gives a copy the ID of an element that was deleted", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 1000, 1000))]));
  const e = new Editor(deck);
  const duplicate = () => {
    expect(e.transact({ operations: duplicateElements(e.deck, ["a"]) }).ok).toBe(true);
    return e.deck.slides[0]!.elements.at(-1)!.id;
  };
  const first = duplicate();
  expect(e.transact({ operations: [{ type: "deleteElement", elementId: first }] }).ok).toBe(true);
  const second = duplicate();
  expect(second).not.toBe(first);
  expect(duplicate()).not.toBe(second);
});

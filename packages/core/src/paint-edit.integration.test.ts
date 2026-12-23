import {
  applyColorEdit,
  applyFillEdit,
  applyLineEdit,
  type Color,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  type Fill,
  patchCellBorders,
  type ShapeElement,
  solidLine,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const red: Color = { kind: "theme", value: "accent1", alpha: 20000, transforms: [{ kind: "lumMod", value: 60000 }] };
const blue: Color = { kind: "rgb", value: "0000FF", alpha: 80000 };

it("色変更は対象の不透明度、不透明度変更は対象のテーマ参照と変換を保つ", () => {
  expect(applyColorEdit(red, { kind: "color", color: blue })).toEqual({ ...blue, alpha: 20000 });
  expect(applyColorEdit(red, { kind: "alpha", alpha: 50000 })).toEqual({ ...red, alpha: 50000 });
  const { alpha: _, ...opaque } = red;
  expect(applyColorEdit(red, { kind: "alpha", alpha: 100000 })).toEqual(opaque);
  expect(applyColorEdit(red, { kind: "alpha", alpha: 0 }).alpha).toBe(0);
});

it.each<Fill>([
  { kind: "none" },
  {
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: red },
      { position: 100000, color: blue },
    ],
  },
  { kind: "pattern", preset: "pct50", foreground: red, background: blue },
  { kind: "image", assetId: "image", crop: { left: 0, top: 0, right: 0, bottom: 0 } },
])("単色以外の塗りへの不透明度変更は何もしない: $kind", (fill) => {
  expect(applyFillEdit(fill, { kind: "alpha", alpha: 30000 })).toBe(fill);
  expect(applyFillEdit(fill, { kind: "color", color: red })).toEqual({ kind: "solid", color: red });
  expect(applyFillEdit(fill, { kind: "none" })).toEqual({ kind: "none" });
});

it("線と罫線は色・不透明度・太さのうち指定した項目だけを変更する", () => {
  const line = { ...solidLine({ kind: "none" }), color: red, width: 38100, dash: "dash" as const };
  expect(applyLineEdit(line, { kind: "color", color: blue })).toEqual({ ...line, color: { ...blue, alpha: 20000 } });
  expect(applyLineEdit({ kind: "none" }, { kind: "alpha", alpha: 20000 })).toEqual({ kind: "none" });
  const borders = { left: line, right: { ...line, color: blue, width: 25400 }, top: { kind: "none" as const }, bottom: line };
  expect(patchCellBorders(borders, { paint: { kind: "alpha", alpha: 50000 } })).toMatchObject({
    left: { width: 38100, color: { ...red, alpha: 50000 } },
    right: { width: 25400, color: { ...blue, alpha: 50000 } },
    top: { kind: "none" },
  });
  expect(patchCellBorders(borders, { width: 12700 })).toMatchObject({
    left: { width: 12700, color: red, dash: "dash" },
    right: { width: 12700, color: blue },
    top: { kind: "solid" },
  });
});

it("keeps what an edit does not name over several edits of several shapes, and undoes and redoes them", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide(
      "s",
      [red, blue].map((color, i) =>
        createShape(String(i), "rect", createFrame(i * 2000000, 0, 1000000, 1000000), {
          fill: { kind: "solid", color },
          line: { ...solidLine({ kind: "none" }), color, width: (i + 1) * 12700 },
        }),
      ),
    ),
  );
  const editor = new Editor(deck),
    before = editor.deck;
  const edit = (props: (shape: ShapeElement) => Partial<Pick<ShapeElement, "fill" | "line">>) => {
    const shapes = editor.deck.slides[0]!.elements as ShapeElement[];
    const operations = shapes.map((shape) => ({ type: "setElementProps" as const, elementId: shape.id, props: props(shape) }));
    expect(editor.transact({ operations }).ok).toBe(true);
  };
  edit(({ fill }) => ({ fill: applyFillEdit(fill, { kind: "alpha", alpha: 30000 }) }));
  edit(({ fill }) => ({ fill: applyFillEdit(fill, { kind: "color", color: blue }) }));
  edit(({ line }) => ({ line: applyLineEdit(line, { kind: "color", color: blue }) }));
  const after = editor.deck;
  expect((after.slides[0]!.elements as ShapeElement[]).map((el) => el.fill)).toEqual(
    [0, 1].map(() => ({ kind: "solid", color: { ...blue, alpha: 30000 } })),
  );
  expect((after.slides[0]!.elements as ShapeElement[]).map((el) => el.line)).toMatchObject([
    { width: 12700, color: { ...blue, alpha: 20000 } },
    { width: 25400, color: blue },
  ]);
  for (let i = 0; i < 3; i++) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  for (let i = 0; i < 3; i++) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

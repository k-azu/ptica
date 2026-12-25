import {
  contentFrame,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  type Fill,
  type Frame,
  frameCapabilities,
  type GroupElement,
  type Line,
  locateElement,
  mixedTextKeys,
  moveBy,
  patchCellBorders,
  patchLine,
  type ShapeElement,
  type SlideElement,
  selectionFormat,
  setElementFrame,
  setSelectionFill,
  setTableRangeSize,
  type TableElement,
  textFontName,
  textFormat,
  underlineFor,
  uniformCellBorders,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const frame = createFrame(100, 200, 1000, 2000);
const red: Fill = { kind: "solid", color: { kind: "rgb", value: "FF0000" } };
const none: Line = { kind: "none" };

function deckOf(...elements: SlideElement[]): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", uri: "memory:img", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("s", elements));
  return deck;
}
const shape = (id: string, overrides: Partial<ShapeElement> = {}) => createShape(id, "rect", frame, overrides);
const element = (deck: Deck, id: string) => locateElement(deck, id)!.element;
function applied(deck: Deck, operations: ReturnType<typeof setElementFrame>): Deck {
  const editor = new Editor(deck);
  const result = editor.transact({ operations });
  if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
  return editor.deck;
}

it("揃っている値と混在を区別し、先頭の値を返す", () => {
  const deck = deckOf(shape("a", { fill: red }), shape("b", { fill: red }), shape("c"));
  expect(selectionFormat(deck, ["a", "b"]).fill).toEqual({ value: red, mixed: false });
  expect(selectionFormat(deck, ["a", "c"]).fill).toEqual({ value: red, mixed: true });
  expect(selectionFormat(deck, ["a", "b"]).line?.mixed).toBe(false);
});

it("設定できない要素を含む選択では共通の書式を返さず、文書にないIDを除く", () => {
  const deck = deckOf(shape("a"), createLine("l", { x: 0, y: 0 }, { x: 100, y: 100 }), createImage("i", "img", frame));
  expect(selectionFormat(deck, ["a", "l"]).fill).toBeNull();
  expect(selectionFormat(deck, ["a", "l"]).line).not.toBeNull();
  expect(selectionFormat(deck, ["a", "i"]).fill).toBeNull();
  expect(selectionFormat(deck, ["a", "i"]).line).not.toBeNull();
  expect(selectionFormat(deck, ["a", "missing"]).elements.map((el) => el.id)).toEqual(["a"]);
  expect(selectionFormat(deck, [])).toEqual({ elements: [], fill: null, line: null });
});

it("sets a fill only on the elements that have one", () => {
  const deck = deckOf(shape("a"), createLine("l", { x: 0, y: 0 }, { x: 100, y: 100 }), createImage("i", "img", frame));
  expect(setSelectionFill(deck, ["a", "l", "i"], red)).toEqual([{ type: "setElementProps", elementId: "a", props: { fill: red } }]);
});

it("tells how the frame of each kind of element can change", () => {
  const table = createTable("t", frame, 2, 2);
  const group = createGroup("g", [shape("c")]);
  expect(frameCapabilities(shape("a"))).toEqual({ line: false, keepsRatio: false, rotate: true });
  expect(frameCapabilities(createLine("l", { x: 0, y: 0 }, { x: 100, y: 100 }))).toEqual({ line: true, keepsRatio: false, rotate: true });
  expect(frameCapabilities(table)).toEqual({ line: false, keepsRatio: false, rotate: false });
  expect(frameCapabilities(group)).toEqual({ line: false, keepsRatio: true, rotate: true });
});

it("指定した項目だけを変え、回転は0以上360度未満にする", () => {
  const deck = deckOf(shape("a"));
  const next = applied(deck, setElementFrame(deck, "a", { x: 500, rot: -5400000 }));
  expect(element(next, "a").frame).toEqual({ ...frame, x: 500, rot: 16200000 });
});

it("表は行列の寸法も一緒に変える", () => {
  const deck = deckOf(createTable("t", frame, 2, 2));
  const next = applied(deck, setElementFrame(deck, "t", { cx: 2000 }));
  const table = element(next, "t") as TableElement;
  expect(table.frame.cx).toBe(2000);
  expect(table.columns.reduce((sum, column) => sum + column.width, 0)).toBe(2000);
});

it("moves the children of a group with it, and turns only the frame", () => {
  const deck = deckOf(createGroup("g", [shape("c")]));
  const before = element(deck, "g") as GroupElement;
  const moved = applied(deck, setElementFrame(deck, "g", { x: before.frame.x + 50 }));
  expect(element(moved, "c").frame.x).toBe(frame.x + 50);
  const turned = applied(deck, setElementFrame(deck, "g", { x: before.frame.x + 50, rot: 5400000 }));
  expect(element(turned, "g").frame).toMatchObject({ x: before.frame.x + 50, rot: 5400000 });
  expect(element(turned, "c").frame.rot).toBe(0);
});

it("places, turns and flips a group by the frame around its children, after they moved out of its own", () => {
  const deck = deckOf(createGroup("g", [shape("a"), shape("b")], { rot: 5400000 }));
  const changed = applied(deck, moveBy(deck, ["a"], -700, 300));
  const group = contentFrame(element(changed, "g"));
  expect(group).not.toEqual(element(changed, "g").frame);
  const at = (patch: Partial<Frame>) => contentFrame(element(applied(changed, setElementFrame(changed, "g", patch)), "g"));
  expect(at({ x: 500 })).toEqual({ ...group, x: 500 });
  expect(at({ y: 40, rot: 0 })).toEqual({ ...group, y: 40, rot: 0 });
  expect(at({ flipH: true })).toEqual({ ...group, flipH: true });
});

it("存在しない要素の変形はエラーにする", () => {
  expect(() => setElementFrame(deckOf(), "missing", { x: 0 })).toThrow("Element not found");
});

it("tells which format of the text differs, between elements and within one", () => {
  const box = (id: string, style: Parameters<typeof createTextRun>[1]) =>
    createTextBox(id, frame, createTextBody([createParagraph([createTextRun("本文", style)])]));
  const runs = createTextBox(
    "runs",
    frame,
    createTextBody([
      createParagraph([createTextRun("一", { size: 1800 }), createTextRun("二", { size: 2400 })]),
      createParagraph([createTextRun("三", { size: 2400 })], { align: "right" }),
    ]),
  );
  const deck = deckOf(
    box("a", { size: 1800, bold: true }),
    box("b", { size: 2400, bold: true }),
    box("c", { size: 1800, underline: "double" }),
    runs,
  );
  const mixed = (...targets: Parameters<typeof mixedTextKeys>[1]) => [...mixedTextKeys(deck, targets)].sort();
  expect(mixed({ elementId: "a" }, { elementId: "b" })).toEqual(["size"]);
  expect(mixed({ elementId: "a" }, { elementId: "c" })).toEqual(["bold", "underline", "underlineOn"]);
  expect(mixed({ elementId: "a" })).toEqual([]);
  expect(mixed({ elementId: "runs" })).toEqual(["align", "size"]);
  // Only the selected characters count, and a caret has one style.
  expect(mixed({ elementId: "runs", from: 0, to: 2 })).toEqual(["size"]);
  expect(mixed({ elementId: "runs", from: 1, to: 2 })).toEqual([]);
  expect(mixed({ elementId: "runs", from: 1, to: 1 })).toEqual([]);
  expect(mixed({ elementId: "runs", from: 1, to: 3 })).toEqual([]);
  expect(mixed({ elementId: "runs", from: 1, to: 4 })).toEqual(["align"]);
});

it("tells each setting of fonts, characters, paragraphs and the box of text that differs", () => {
  const name = (value: string) => ({ kind: "name", value }) as const;
  const box = (id: string, style: Parameters<typeof createTextRun>[1], paragraph: Parameters<typeof createParagraph>[1], body = {}) =>
    createTextBox(id, frame, { ...createTextBody([createParagraph([createTextRun("本文", style)], paragraph)]), ...body });
  const fonts = { latin: name("Arial"), eastAsian: name("Meiryo") };
  const deck = deckOf(
    box("a", { fonts }, {}),
    box("font", { fonts: { ...fonts, latin: name("Georgia") } }, {}),
    box("characters", { fonts, baseline: 30000, characterSpacing: 100, link: { url: "https://example.com/" }, caps: "all" }, {}),
    box("paragraph", { fonts }, { lineSpacing: { kind: "percent", value: 150000 }, spaceBefore: { kind: "points", value: 600 } }),
    box("indent", { fonts }, { marginLeft: 127000, indent: -127000 }),
    box("box", { fonts }, {}, { vertical: "eaVert", anchor: "bottom" }),
  );
  const differs = (id: string) => [...mixedTextKeys(deck, [{ elementId: "a" }, { elementId: id }])].sort();
  expect(differs("font")).toEqual(["latin"]);
  expect(differs("characters")).toEqual(["baseline", "caps", "characterSpacing", "link"]);
  expect(differs("paragraph")).toEqual(["lineSpacing", "spaceBefore"]);
  // The first line starts at the same place, and the others do not.
  expect(differs("indent")).toEqual(["marginLeft"]);
  expect(differs("box")).toEqual(["anchor", "vertical"]);
});

it("線がないときは既定の線から始め、変更した項目だけを重ねる", () => {
  const solid = patchLine(none, { width: 25400 });
  expect(solid).toMatchObject({ kind: "solid", width: 25400, dash: "solid", color: { kind: "rgb", value: "000000" } });
  const next = patchLine(solid, { dash: "dash", tailEnd: "arrow" });
  expect(next).toMatchObject({ width: 25400, dash: "dash", tailEnd: { type: "arrow", width: "med", length: "med" } });
  expect(next.headEnd.type).toBe("none");
});

it("下線を付けるときは今の種類を保つ", () => {
  const box = createTextBox("x", frame, createTextBody([createParagraph([createTextRun("本文", { underline: "double" })])]));
  const deck = deckOf(box);
  const style = textFormat(deck, [{ elementId: "x" }])!.style;
  expect(underlineFor(style, true)).toBe("double");
  expect(underlineFor(style, false)).toBe("none");
  expect(underlineFor({ ...style, underline: "none" }, true)).toBe("single");
});

it("文字の書式は段落と本文も返し、テーマのフォントを名前へ解決する", () => {
  const box = createTextBox(
    "x",
    frame,
    createTextBody([createParagraph([createTextRun("一")]), createParagraph([createTextRun("二")], { align: "right" })]),
  );
  const deck = deckOf(box);
  const format = textFormat(deck, [{ elementId: "x", from: 2, to: 3 }])!;
  expect(format.paragraph.align).toBe("right");
  expect(format.body.paragraphs).toHaveLength(2);
  const style = {
    ...format.style,
    fonts: { latin: { kind: "theme", value: "major" }, eastAsian: { kind: "name", value: "游ゴシック" } },
  } as const;
  expect(textFontName(style, "latin", deck.theme)).toBe(deck.theme.fonts.major.latin);
  expect(textFontName(style, "eastAsian", deck.theme)).toBe("游ゴシック");
});

it("draws no border of width 0", () => {
  const color = { kind: "rgb", value: "112233" } as const;
  expect(uniformCellBorders(color, 0).top).toEqual({ kind: "none" });
  expect(uniformCellBorders(color, 12700).left).toEqual({ kind: "solid", color, width: 12700, dash: "solid" });
});

it("sets the size of each column and row of a range, and the frame of the table with them", () => {
  const table = createTable("t", frame, 3, 3);
  const deck = deckOf(table);
  const range = { row: 0, column: 1, rowSpan: 1, columnSpan: 2 };
  const next = element(applied(deck, setTableRangeSize(table, range, { width: 3000 })), "t") as TableElement;
  expect(next.columns.map(({ width }) => width)).toEqual([table.columns[0]!.width, 3000, 3000]);
  expect(next.frame.cx).toBe(table.columns[0]!.width + 6000);
  expect([next.rows, next.frame.cy]).toEqual([table.rows, table.frame.cy]);
  const lower = element(applied(deck, setTableRangeSize(table, range, { height: 5000 })), "t") as TableElement;
  expect(lower.rows.map(({ height }) => height)).toEqual([5000, table.rows[1]!.height, table.rows[2]!.height]);
});

it("patchCellBorders は辺ごとの線種と不透明度を保ち、色を省くと辺ごとの色も保つ", () => {
  const red = { kind: "rgb", value: "FF0000", alpha: 40000 } as const,
    blue = { kind: "rgb", value: "0000FF" } as const;
  const dashed = { kind: "solid", color: red, width: 12700, dash: "dash" } as const;
  const borders = { left: dashed, top: { kind: "none" }, right: dashed, bottom: dashed } as const;
  expect(patchCellBorders(borders, { width: 25400 }, blue)).toEqual({
    left: { ...dashed, width: 25400 },
    top: { kind: "solid", color: blue, width: 25400, dash: "solid" },
    right: { ...dashed, width: 25400 },
    bottom: { ...dashed, width: 25400 },
  });
  expect(patchCellBorders(borders, { paint: { kind: "color", color: blue } }).left).toEqual({
    ...dashed,
    color: { ...blue, alpha: 40000 },
  });
  expect(patchCellBorders(borders, { width: 0 }).left).toEqual({ kind: "none" });
});

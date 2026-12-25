// @vitest-environment happy-dom
// An agent changes the document while the person uses a field of the format panel or the color picker, which keeps the
// panel from drawing itself again. What the person then applies changes only what they touched.

import { createDocumentEditor } from "@ptica/canvas";
import {
  createEmptyDeck,
  createFrame,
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
  type Fill,
  type Operation,
  type SlideElement,
  setHeaderFooter,
  setPageNumbering,
} from "@ptica/extension-office/model";
import { afterEach, describe, expect, it } from "vitest";
import { nextFrame as frame, openPopover, setField } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const rgb = (value: string) => ({ kind: "rgb" as const, value });
const end = { type: "none", width: "med", length: "med" } as const;
const line = (width: number, color = "000000") =>
  ({ kind: "solid", color: rgb(color), width, dash: "solid", headEnd: end, tailEnd: end }) as const;
const gradient = (last: string): Fill => ({
  kind: "gradient",
  angle: 0,
  scaled: false,
  stops: [
    { position: 0, color: rgb("000000") },
    { position: 100000, color: rgb(last) },
  ],
});
const pattern = (preset: "pct50" | "cross") => ({ kind: "pattern", preset, foreground: rgb("000000"), background: rgb("FFFFFF") }) as const;
const picture = (tile?: { x: number; y: number; scaleX: number; scaleY: number; alignment: "tl"; flip: "none" }) =>
  ({ kind: "image", assetId: "photo", crop: { left: 0, top: 0, right: 0, bottom: 0 }, ...(tile && { tile }) }) as const;
const paragraph = (props: Parameters<typeof createParagraph>[1]) => createTextBody([createParagraph([createTextRun("Text")], props)]);
const box = createFrame(0, 0, 3000000, 1000000);
const shape = (props: Partial<Extract<SlideElement, { type: "shape" }>>) => createShape("a", "rect", box, props);
const setA = (props: Extract<Operation, { type: "setElementProps" }>["props"]): Operation => ({
  type: "setElementProps",
  elementId: "a",
  props,
});
const setSlide = (props: Extract<Operation, { type: "setSlideProps" }>["props"]): Operation => ({
  type: "setSlideProps",
  slideId: "s1",
  props,
});
const setParagraph = (props: Extract<Operation, { type: "setParagraphProps" }>["props"]): Operation => ({
  type: "setParagraphProps",
  elementId: "a",
  index: 0,
  props,
});

function open(elements: SlideElement[], prepare: (deck: Deck) => Operation[] = () => []): void {
  const deck = createEmptyDeck();
  deck.assets = [{ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 8, pixelHeight: 4 }];
  deck.slides.push(createSlide("s1", elements), createSlide("s2"));
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, images: { photo: new Uint8Array([137, 80, 78, 71]) } });
  const operations = prepare(ui.canvas.editor.deck);
  if (operations.length) agent.edit(...operations);
}
const agent = {
  /** The agent writes into the document that the editor holds. */
  edit(...operations: Operation[]): void {
    expect(ui.canvas.editor.transact({ operations, origin: "external" })).toMatchObject({ ok: true });
  },
  /** The host shows the document that the agent wrote in place of the one before it. */
  document(...operations: Operation[]): void {
    const { editor } = ui.canvas;
    const next = editor.propose({ baseVersion: editor.version, operations, origin: "external" }).preview!;
    ui.canvas.setDocument(createDocumentEditor(next, { document }), ui.canvas.images.store, { preserveView: true });
  },
};
/** A field of the panel, or of the popover that is open. */
const field = (label: string) => {
  const places: Element[] = [...document.querySelectorAll(".pg-popover")].reverse().concat(root.querySelector(".pg-properties")!);
  const node = places
    .map((place) =>
      place.querySelector<HTMLInputElement | HTMLSelectElement>(
        `input[aria-label="${label}"], select[aria-label="${label}"], button[aria-label="${label}"]`,
      ),
    )
    .find(Boolean);
  if (!node) throw new Error(`No field: ${label}`);
  return node;
};
/** The person types a value, the agent writes, and the person presses Enter. */
async function apply(label: string, value: string | boolean, during: () => void): Promise<void> {
  const input = field(label);
  if (input.type === "color") {
    // A color applies as it is chosen, so nothing of it waits.
    during();
    await setField(field(label), value);
    return;
  }
  input.focus();
  if (typeof value === "boolean") (input as HTMLInputElement).checked = value;
  else input.value = value;
  input.dispatchEvent(new Event("input", { bubbles: true }));
  during();
  expect(field(label)).toBe(input);
  await setField(input, value);
}
const a = () => ui.canvas.editor.deck.slides[0]!.elements[0]!;
const slide = () => ui.canvas.editor.deck.slides[0]!;
const deck = () => ui.canvas.editor.deck;

interface Case {
  what: string;
  elements: SlideElement[];
  prepare?: (deck: Deck) => Operation[];
  scope?: "slide" | "document";
  /** The field whose popover has the field. */
  popover?: string;
  /** What the person does before. */
  before?: () => void;
  label: string;
  value: string | boolean;
  /** What the agent writes meanwhile. */
  writes: Operation | ((deck: Deck) => Operation[]);
  read: () => unknown;
  /** What the person set, with what the agent wrote. */
  expected: object;
}
const cell = () => {
  const table = a();
  return table.type === "table" ? table : undefined;
};
const text = () => {
  const element = a();
  return element.type === "shape" ? element.text! : undefined;
};
const footer = { footer: { enabled: true, text: "Old" }, date: { enabled: true, mode: "fixed" as const, text: "Old date" } };
const cases: Case[] = [
  {
    what: "the position of a shape",
    elements: [shape({})],
    label: "位置X(cm)",
    value: "1",
    writes: setA({ frame: { ...box, cy: 2000000 } }),
    read: () => a().frame,
    expected: { x: 360000, cy: 2000000 },
  },
  {
    what: "an end of a line",
    elements: [createLine("a", { x: 0, y: 0 }, { x: 3600000, y: 3600000 })],
    label: "始点X(cm)",
    value: "1",
    writes: setA({ frame: createFrame(0, 1800000, 3600000, 1800000) }),
    read: () => a().frame,
    expected: { x: 360000, y: 1800000, cx: 3240000, cy: 1800000 },
  },
  {
    what: "the width of an outline",
    elements: [shape({ line: line(12700) })],
    label: "線の太さ(pt)",
    value: "3",
    writes: setA({ line: line(12700, "FF0000") }),
    read: () => (a() as { line: unknown }).line,
    expected: { width: 38100, color: rgb("FF0000") },
  },
  {
    what: "the angle of a gradient",
    elements: [shape({ fill: gradient("FFFFFF") })],
    popover: "塗りの色",
    label: "グラデーションの角度(度)",
    value: "90",
    writes: setA({ fill: gradient("FF0000") }),
    read: () => (a() as { fill: unknown }).fill,
    expected: { ...gradient("FF0000"), angle: 5400000 },
  },
  {
    what: "a field of a gradient that the agent replaced with a color",
    elements: [shape({ fill: gradient("FFFFFF") })],
    popover: "塗りの色",
    label: "グラデーションの角度(度)",
    value: "90",
    writes: setA({ fill: { kind: "solid", color: rgb("FF0000") } }),
    read: () => (a() as { fill: unknown }).fill,
    expected: { kind: "solid", color: rgb("FF0000") },
  },
  {
    what: "a color of a pattern",
    elements: [shape({ fill: pattern("pct50") })],
    popover: "塗りの色",
    label: "線の色",
    value: "#00ff00",
    writes: setA({ fill: pattern("cross") }),
    read: () => (a() as { fill: unknown }).fill,
    expected: { ...pattern("cross"), foreground: rgb("00FF00") },
  },
  {
    what: "the opacity of a picture fill",
    elements: [shape({ fill: picture() })],
    popover: "塗りの色",
    label: "不透明度(%)",
    value: "50",
    writes: setA({ fill: { ...picture(), crop: { left: 25000, top: 0, right: 0, bottom: 0 } } }),
    read: () => (a() as { fill: unknown }).fill,
    expected: { alpha: 50000, crop: { left: 25000 } },
  },
  {
    what: "a tile of a picture fill",
    elements: [shape({ fill: picture({ x: 0, y: 0, scaleX: 100000, scaleY: 100000, alignment: "tl", flip: "none" }) })],
    popover: "塗りの色",
    label: "大きさ(%)",
    value: "50",
    writes: setA({ fill: picture({ x: 0, y: 0, scaleX: 100000, scaleY: 25000, alignment: "tl", flip: "none" }) }),
    read: () => (a() as { fill: unknown }).fill,
    expected: { tile: { scaleX: 50000, scaleY: 12500 } },
  },
  {
    what: "the crop of an image",
    elements: [createImage("a", "photo", box)],
    before: () => ui.canvas.startCropping("a"),
    label: "左の切り抜き(%)",
    value: "10",
    writes: setA({ crop: { left: 0, top: 0, right: 30000, bottom: 0 }, frame: { ...box, cx: 1500000 } }),
    read: () => a(),
    expected: { crop: { left: 10000, right: 30000 }, frame: { cx: 1500000 } },
  },
  {
    what: "a margin of a text box",
    elements: [createTextBox("a", box, paragraph({}))],
    label: "縦の余白(cm)",
    value: "1",
    writes: { type: "setTextBodyProps", elementId: "a", props: { insets: { left: 1, top: 2, right: 3, bottom: 4 } } },
    read: () => text()!.insets,
    expected: { left: 1, top: 360000, right: 3, bottom: 360000 },
  },
  {
    what: "the number that a list starts at",
    elements: [createTextBox("a", box, paragraph({ bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 } }))],
    popover: "記号の種類・色・開始番号",
    label: "始めの番号",
    value: "5",
    writes: setParagraph({ bullet: { kind: "number", scheme: "alphaUcPeriod", startAt: 1 } }),
    read: () => text()!.paragraphs[0]!.bullet,
    expected: { scheme: "alphaUcPeriod", startAt: 5 },
  },
  {
    what: "the place of a bullet",
    elements: [createTextBox("a", box, paragraph({ marginLeft: 254000, indent: 0 }))],
    label: "1行目の位置(cm)",
    value: "1",
    writes: setParagraph({ marginLeft: 508000 }),
    read: () => text()!.paragraphs[0],
    expected: { marginLeft: 508000, indent: -148000 },
  },
  {
    what: "a space before a paragraph in another unit",
    elements: [createTextBox("a", box, paragraph({ spaceBefore: { kind: "points", value: 1000 } }))],
    label: "段落前の間隔",
    value: "50 %",
    writes: setParagraph({ spaceBefore: { kind: "points", value: 5000 } }),
    read: () => text()!.paragraphs[0]!.spaceBefore,
    expected: { kind: "percent", value: 50000 },
  },
  {
    what: "a line spacing in another unit",
    elements: [createTextBox("a", box, paragraph({ lineSpacing: { kind: "percent", value: 100000 } }))],
    label: "行間",
    value: "20 pt",
    writes: setParagraph({ lineSpacing: { kind: "percent", value: 20000 } }),
    read: () => text()!.paragraphs[0]!.lineSpacing,
    expected: { kind: "points", value: 2000 },
  },
  {
    what: "the default space between tabs",
    elements: [createTextBox("a", box, paragraph({ tabs: [{ position: 127000, align: "left" }] }))],
    label: "Tab の幅(cm)",
    value: "1",
    writes: setParagraph({ tabs: [{ position: 254000, align: "right" }] }),
    read: () => text()!.paragraphs[0],
    expected: { defaultTabSize: 360000, tabs: [{ position: 254000, align: "right" }] },
  },
  {
    what: "the background of a slide",
    elements: [],
    prepare: () => [setSlide({ background: gradient("FFFFFF") })],
    popover: "背景の色",
    label: "グラデーションの角度(度)",
    value: "90",
    writes: setSlide({ background: gradient("FF0000") }),
    read: () => slide().background,
    expected: { ...gradient("FF0000"), angle: 5400000 },
  },
  {
    what: "a color of the theme",
    elements: [],
    scope: "document",
    label: "アクセント 2",
    value: "#654321",
    writes: ({ theme }) => [{ type: "setDeckProps", props: { theme: { ...theme, colors: { ...theme.colors, accent1: "123456" } } } }],
    read: () => deck().theme,
    expected: { colors: { accent1: "123456", accent2: "654321" } },
  },
  {
    what: "the first page number",
    elements: [],
    prepare: (deck) => setPageNumbering(deck, { enabled: true, start: 1 }),
    scope: "document",
    label: "1枚目の番号",
    value: "5",
    writes: (deck) => setPageNumbering(deck, { enabled: false }),
    read: () => deck().pageNumbering,
    expected: { enabled: false },
  },
  {
    what: "the text of the footer",
    elements: [],
    prepare: (deck) => setHeaderFooter(deck, footer),
    scope: "document",
    label: "フッターの文字",
    value: "Mine",
    writes: (deck) => setHeaderFooter(deck, { ...footer, date: { ...footer.date, text: "New date" } }),
    read: () => deck().headerFooter,
    expected: { footer: { text: "Mine" }, date: { text: "New date" } },
  },
];

describe.each(["edit", "document"] as const)("a change that arrives as a new %s", (as) => {
  it.each(cases)(
    "stays when the person then applies $what",
    async ({ elements, prepare, scope, popover, before, label, value, writes, read, expected }) => {
      open(elements, prepare);
      if (scope === "document") ui.showScope("document");
      else if (elements.length) ui.canvas.select(["a"]);
      before?.();
      if (popover) openPopover(field(popover));
      await apply(label, value, () => agent[as](...(typeof writes === "function" ? writes(deck()) : [writes])));
      expect(read()).toMatchObject(expected);
    },
  );
});

it("changes only the side of a table cell that the person typed", async () => {
  const table = createTable("a", box, 2, 2);
  open([table]);
  ui.canvas.selectCells({ tableId: "a", anchor: table.cells[0]!.id, focus: table.cells[0]!.id });
  await apply("列の幅(cm)", "2", () =>
    agent.edit(setA({ rows: table.rows.map((row) => ({ ...row, height: 720000 })), frame: { ...box, cy: 1440000 } })),
  );
  expect(cell()!.columns[0]!.width).toBe(720000);
  expect(cell()!.rows[0]!.height).toBe(720000);
});

it("adds a row beside the selected cell where that cell is by now", () => {
  const table = createTable("a", box, 2, 2);
  open([table]);
  ui.canvas.selectCells({ tableId: "a", anchor: table.cells[2]!.id, focus: table.cells[2]!.id });
  root.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="行と列"]')!.click();
  const { frame: size, cells, rows } = cell()!;
  const kept = cells.filter((one) => one.row === 1).map((one) => ({ ...one, row: 0 }));
  agent.edit(setA({ rows: rows.slice(1), cells: kept, frame: { ...size, cy: rows[1]!.height } }));
  const items = root.querySelectorAll<HTMLButtonElement>('.pg-bubble-popover [role="menuitem"]');
  [...items].find((item) => item.textContent === "行を上に追加")!.click();
  expect(cell()!.rows).toHaveLength(2);
  expect(cell()!.cells.find((one) => one.id === kept[0]!.id)).toMatchObject({ row: 1 });
});

it.each(["edit", "document"] as const)(
  "keeps the width of an outline when the person picks its color in a picker left open, as a new %s",
  async (as) => {
    open([shape({ line: line(12700) })]);
    ui.canvas.select(["a"]);
    field("線の色").click();
    agent[as](setA({ line: line(50800) }));
    root.querySelector<HTMLElement>('.pg-color-picker [aria-label="テーマの色 アクセント 1"]')!.click();
    await frame();
    expect(a()).toMatchObject({ line: { color: { kind: "theme", value: "accent1" }, width: 50800 } });
  },
);

describe("a menu of the slide list that was open while the agent changed the slides", () => {
  const ids = () => deck().slides.map((one) => one.id);
  const sections = [
    { id: "x", name: "X", slideIds: ["s1"] },
    { id: "y", name: "Y", slideIds: ["s2"] },
  ];
  const openMenu = (selector: string) =>
    root.querySelector(selector)!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  const choose = (label: string) =>
    [...document.querySelectorAll<HTMLElement>('[role="menuitem"]')].find((item) => item.firstChild!.textContent === label)!.click();

  it("adds and moves slides beside the slide that the menu is for", () => {
    open([]);
    openMenu('.pg-thumb[data-slide-id="s1"]');
    agent.edit({ type: "insertSlide", index: 0, slide: createSlide("new") });
    choose("スライドを追加");
    expect(ids()).toEqual(["new", "s1", expect.any(String), "s2"]);
    ui.canvas.undo();
    expect(ids()).toEqual(["new", "s1", "s2"]);
    openMenu('.pg-thumb[data-slide-id="s2"]');
    agent.edit({ type: "insertSlide", index: 0, slide: createSlide("newer") });
    choose("並べ替え");
    choose("前へ");
    expect(ids()).toEqual(["newer", "new", "s2", "s1"]);
  });

  it("leaves a slide hidden that the agent hid meanwhile", () => {
    open([]);
    openMenu('.pg-thumb[data-slide-id="s1"]');
    agent.edit(setSlide({ hidden: true }));
    choose("発表で飛ばす");
    expect(slide().hidden).toBe(true);
  });

  it("moves a section from where it is by now", () => {
    open([], () => [{ type: "setDeckProps", props: { sections } }]);
    openMenu('.pg-section-header[data-section-id="y"]');
    agent.edit(
      { type: "insertSlide", index: 0, slide: createSlide("new") },
      { type: "setDeckProps", props: { sections: [{ id: "z", name: "Z", slideIds: ["new"] }, ...sections] } },
    );
    choose("セクションを上へ");
    expect(deck().sections!.map((section) => section.id)).toEqual(["z", "y", "x"]);
  });
});

it("does not merge the whole table when the selected cells disappear before clicking merge", () => {
  const table = createTable("tbl", createFrame(0, 0, 2000000, 1000000), 2, 2);
  open([table]);
  ui.canvas.selectCells({ tableId: "tbl", anchor: table.cells[0]!.id, focus: table.cells[1]!.id });
  const mergeButton = root.querySelector<HTMLButtonElement>('button[aria-label="セルを結合"]')!;
  // Clear cell selection right before clicking merge (as when an external edit deletes the focused cell).
  ui.canvas.selectCells(null);
  mergeButton.click();
  const updated = deck().slides[0]!.elements[0]!;
  expect(updated.type === "table" && updated.cells.length).toBe(4);
});

it("closes the color picker when switching to another document with the same first slide ID", () => {
  open([shape({ line: line(12700) })]);
  ui.canvas.select(["a"]);
  field("線の色").click();
  expect(root.querySelector(".pg-color-picker")).not.toBeNull();
  const other = createEmptyDeck();
  other.slides = [createSlide("s1", [shape({ id: "b" })])];
  ui.replaceDocument(other, {});
  expect(root.querySelector(".pg-color-picker")).toBeNull();
});

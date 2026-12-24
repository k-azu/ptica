// @vitest-environment happy-dom
import { solidLine } from "@ptica/core/engine";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Fill,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { chooseFillKind, colorPickers, nextFrame as frame, openColorPicker, press, setField } from "../../../tests/fixtures/panel.ts";
import { ColorPicker } from "./color-picker.ts";
import { StandardEditor } from "./standard-editor.ts";

let picker: ColorPicker | undefined, ui: StandardEditor | undefined;
afterEach(() => {
  picker?.dispose();
  ui?.dispose();
  picker = undefined;
  ui = undefined;
  document.body.replaceChildren();
  localStorage.clear();
});
/** In the innermost popover first, which lies over the panel. */
function find<T extends HTMLElement>(selector: string): T {
  const places = [...colorPickers().reverse(), document.querySelector<HTMLElement>(".pg-inspector")!];
  return places.map((place) => place.querySelector<T>(selector)).find(Boolean) ?? null!;
}
const button = (label: string) => find<HTMLButtonElement>(`button[aria-label="${label}"]`);
const field = (label: string) => find<HTMLInputElement>(`input[aria-label="${label}"]`);
const pick = (label: string) => button(`テーマの色 ${label}`).click();

it("applies a color of the theme as a reference, offers it as a recent one for another field, and undoes both", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000))]));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  ui.canvas.select(["shape"]);
  field("塗りの色").click();
  pick("アクセント 2");
  const shape = () => ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape().fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent2" } });
  await closePanel();
  // A color gives a shape without a line one.
  field("線の色").click();
  expect(button("最近使った色 アクセント 2")).not.toBeNull();
  button("最近使った色 アクセント 2").click();
  expect(shape().line.kind === "solid" && (shape().line as { color: unknown }).color).toEqual({ kind: "theme", value: "accent2" });
  ui.canvas.undo();
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(deck);
});

/** Moves the bar of the opacity through some values without letting go, and then lets go. */
async function slide(...values: number[]) {
  const range = field("不透明度");
  for (const value of values) {
    range.value = String(value);
    range.dispatchEvent(new Event("input", { bubbles: true }));
    await frame();
  }
  range.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
}
/** Closes the popovers that are open, one Escape for each. */
async function closePanel() {
  while (colorPickers().length) press(colorPickers().at(-1)!, "Escape");
  await frame();
}
const nameOf = (label: string) => document.querySelector(`.pg-inspector input[aria-label="${label}"]`)!.closest(".pg-color")!.textContent;
function open(...elements: NonNullable<Parameters<typeof createSlide>[1]>) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return { deck, root };
}

it("changes the opacity of a color of the theme as the bar moves, and undoes one drag at once", async () => {
  const { deck } = open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const shape = () => ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
  const before = shape().fill;
  const input = field("塗りの色");
  input.click();
  const range = field("不透明度");
  for (const value of [80, 60, 40]) {
    range.value = String(value);
    range.dispatchEvent(new Event("input", { bubbles: true }));
    await frame();
    expect(shape().fill).toMatchObject({ kind: "solid", color: { ...(before as { color: object }).color, alpha: value * 1000 } });
    // The panel and the popover wait until the drag ends.
    expect([field("不透明度"), document.querySelector('.pg-inspector [aria-label="塗りの色"]')]).toEqual([range, input]);
    expect(field("不透明度(%)").value).toBe(String(value));
  }
  range.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(nameOf("塗りの色")).toBe("アクセント 1 40%");
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(deck);
  expect(field("不透明度(%)").value).toBe("100");
});

it("applies a typed value by Enter with the focus still in the popover, which Escape then closes", async () => {
  open(
    createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000), { fill: { kind: "solid", color: { kind: "rgb", value: "112233" } } }),
  );
  ui!.canvas.select(["shape"]);
  openColorPicker(field("塗りの色"));
  const code = field("色コード");
  code.focus();
  code.value = "#ABCDEF";
  // A browser tells of the change when the field is left, and happy-dom does not.
  code.addEventListener("blur", () => code.dispatchEvent(new Event("change", { bubbles: true })), { once: true });
  code.dispatchEvent(new Event("input", { bubbles: true }));
  press(code, "Enter");
  await frame();
  expect(ui!.canvas.editor.deck.slides[0]!.elements[0]).toMatchObject({ fill: { color: { value: "ABCDEF" } } });
  expect(document.activeElement?.getAttribute("aria-label")).toBe("色コード");
  press(document.activeElement!, "Escape");
  expect(colorPickers()).toEqual([]);
});

it("puts the opacity back that a drag began with on Escape, and the popover stays", async () => {
  const { deck } = open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  field("塗りの色").click();
  const range = field("不透明度");
  range.value = "20";
  range.dispatchEvent(new Event("input", { bubbles: true }));
  await frame();
  expect(ui!.canvas.editor.deck).not.toEqual(deck);
  press(range, "Escape");
  await frame();
  expect(ui!.canvas.editor.deck).toEqual(deck);
  expect(ui!.canvas.editor.canUndo).toBe(false);
  expect(colorPickers()).toHaveLength(1);
  expect(field("不透明度(%)").value).toBe("100");
});

it("keeps the opacity with another color, and has no alpha at 100%", async () => {
  open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const color = () => ((ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).fill as { color: object }).color;
  field("塗りの色").click();
  await slide(30);
  pick("アクセント 2");
  await frame();
  expect(color()).toEqual({ kind: "theme", value: "accent2", alpha: 30000 });
  // The picker stays open for the field that the panel drew again.
  expect(document.querySelector(".pg-color-picker")).not.toBeNull();
  expect(field("塗りの色").getAttribute("aria-expanded")).toBe("true");
  expect(field("不透明度(%)").value).toBe("30");
  await slide(100);
  await closePanel();
  expect(color()).toEqual({ kind: "theme", value: "accent2" });
});

it("changes the opacity of the fill from the bubble as one step of Undo", async () => {
  const { deck } = open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const before = ui!.canvas.editor.deck;
  document.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="塗り"]')!.click();
  await slide(80, 35);
  await closePanel();
  expect(((ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).fill as { color: { alpha?: number } }).color.alpha).toBe(35000);
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(before);
  expect(ui!.canvas.editor.deck).toEqual(deck);
});

it("changes only the opacity of shapes with different colors, and keeps each color and width", async () => {
  const solid = (value: string) => ({ kind: "solid", color: { kind: "rgb", value } }) as const;
  const line = (value: string, width: number) => ({ ...solidLine({ kind: "none" }), color: { kind: "rgb", value } as const, width });
  const { deck } = open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: solid("112233"), line: line("AA0000", 12700) }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { fill: solid("445566"), line: line("00AA00", 25400) }),
    createShape("c", "rect", createFrame(4000000, 0, 1000000, 1000000), { fill: { kind: "none" }, line: { kind: "none" } }),
  );
  ui!.canvas.select(["a", "b", "c"]);
  await frame();
  const shapes = () => ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[];
  expect(nameOf("塗りの色")).toBe("混在");
  field("塗りの色").click();
  await slide(70, 40);
  await closePanel();
  expect(shapes().map((shape) => shape.fill)).toEqual([
    { kind: "solid", color: { kind: "rgb", value: "112233", alpha: 40000 } },
    { kind: "solid", color: { kind: "rgb", value: "445566", alpha: 40000 } },
    { kind: "none" },
  ]);
  expect(nameOf("塗りの色")).toBe("混在");
  field("線の色").click();
  await slide(60);
  await closePanel();
  expect(shapes().map((shape) => shape.line)).toEqual([
    { ...line("AA0000", 12700), color: { kind: "rgb", value: "AA0000", alpha: 60000 } },
    { ...line("00AA00", 25400), color: { kind: "rgb", value: "00AA00", alpha: 60000 } },
    { kind: "none" },
  ]);
  // A color goes to all of them.
  field("塗りの色").click();
  pick("アクセント 2");
  await frame();
  expect(shapes()[1]!.fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent2", alpha: 40000 } });
  ui!.canvas.undo();
  ui!.canvas.undo();
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(deck);
});

it("changes only the color or the width of several lines, and keeps the rest of each", async () => {
  const dashed = { ...solidLine({ kind: "none" }), color: { kind: "rgb", value: "AA0000" } as const, width: 12700, dash: "dash" as const };
  const thick = { ...solidLine({ kind: "none" }), color: { kind: "rgb", value: "00AA00" } as const, width: 25400 };
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { line: dashed }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { line: thick }),
  );
  ui!.canvas.select(["a", "b"]);
  await frame();
  const lines = () => (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.line);
  field("線の色").click();
  pick("アクセント 2");
  await frame();
  const color = { kind: "theme", value: "accent2" };
  expect(lines()).toEqual([
    { ...dashed, color },
    { ...thick, color },
  ]);
  const width = field("線の太さ(pt)");
  width.value = "3";
  width.dispatchEvent(new Event("input", { bubbles: true }));
  width.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(lines()).toEqual([
    { ...dashed, color, width: 38100 },
    { ...thick, color, width: 38100 },
  ]);
});

it("changes only the opacity of a stop in several gradients, and keeps the colors and the other fills", async () => {
  const gradient = (first: string, second: string, angle: number): Fill => ({
    kind: "gradient",
    angle,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: first } },
      { position: 100000, color: { kind: "rgb", value: second } },
    ],
  });
  const solid: Fill = { kind: "solid", color: { kind: "rgb", value: "123456" } };
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: gradient("111111", "222222", 0) }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { fill: gradient("333333", "444444", 5400000) }),
    createShape("c", "rect", createFrame(4000000, 0, 1000000, 1000000), { fill: solid }),
  );
  ui!.canvas.select(["a", "b", "c"]);
  await frame();
  const gradients = openColorPicker(field("塗りの色"));
  gradients.querySelectorAll<HTMLElement>(".pg-gradient-stop")[1]!.focus();
  await setField(field("分岐点の不透明度(%)"), "30");
  await closePanel();
  const withAlpha = (fill: Fill) => {
    if (fill.kind !== "gradient") throw new Error("Not a gradient");
    return { ...fill, stops: [fill.stops[0]!, { ...fill.stops[1]!, color: { ...fill.stops[1]!.color, alpha: 30000 } }] };
  };
  expect((ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.fill)).toEqual([
    withAlpha(gradient("111111", "222222", 0)),
    withAlpha(gradient("333333", "444444", 5400000)),
    solid,
  ]);
});

it("keeps the opacity of each shape when they get one color", async () => {
  const solid = (value: string, alpha?: number): Fill => ({
    kind: "solid",
    color: { kind: "rgb", value, ...(alpha ? { alpha } : {}) },
  });
  const line = (alpha: number) => ({ ...solidLine({ kind: "none" }), color: { kind: "rgb", value: "AA0000", alpha } as const });
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: solid("112233", 30000), line: line(20000) }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { fill: solid("445566"), line: line(90000) }),
  );
  ui!.canvas.select(["a", "b"]);
  await frame();
  const shapes = () => ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[];
  field("塗りの色").click();
  pick("アクセント 2");
  await frame();
  expect(shapes().map((shape) => shape.fill)).toEqual([
    { kind: "solid", color: { kind: "theme", value: "accent2", alpha: 30000 } },
    { kind: "solid", color: { kind: "theme", value: "accent2" } },
  ]);
  await closePanel();
  field("線の色").click();
  pick("アクセント 3");
  await frame();
  expect(shapes().map((shape) => (shape.line as { color: unknown }).color)).toEqual([
    { kind: "theme", value: "accent3", alpha: 20000 },
    { kind: "theme", value: "accent3", alpha: 90000 },
  ]);
});

it("keeps the opacity of each run when text gets one color", async () => {
  const style = (alpha: number) => ({ color: { kind: "rgb", value: "FF0000", alpha } as const });
  open(
    createTextBox(
      "text",
      createFrame(0, 0, 3000000, 1000000),
      createTextBody([createParagraph([createTextRun("一", style(30000)), createTextRun("二", style(80000))])]),
    ),
  );
  ui!.canvas.select(["text"]);
  await frame();
  field("文字の色").click();
  pick("アクセント 2");
  await frame();
  const runs = (ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines;
  expect(runs.map((run) => run.style.color)).toEqual([
    { kind: "theme", value: "accent2", alpha: 30000 },
    { kind: "theme", value: "accent2", alpha: 80000 },
  ]);
});

it("changes the lines of a selection whose first shape has none", async () => {
  const solid = { ...solidLine({ kind: "none" }), color: { kind: "rgb", value: "00AA00" } as const, width: 25400 };
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { line: { kind: "none" } }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { line: solid }),
  );
  ui!.canvas.select(["a", "b"]);
  await frame();
  const lines = () => (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.line);
  field("線の色").click();
  await slide(50);
  await closePanel();
  expect(lines()).toEqual([{ kind: "none" }, { ...solid, color: { ...solid.color, alpha: 50000 } }]);
  const width = field("線の太さ(pt)");
  width.value = "3";
  width.dispatchEvent(new Event("input", { bubbles: true }));
  width.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(lines()[1]).toMatchObject({ width: 38100, color: { value: "00AA00", alpha: 50000 } });
  expect(lines()[0]).toMatchObject({ kind: "solid", width: 38100 });
});

it("changes the angle, a color and the order of several gradients, and keeps the rest and the other fills", async () => {
  const gradient = (first: string, second: string, angle: number): Fill => ({
    kind: "gradient",
    angle,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: first, alpha: 40000 } },
      { position: 100000, color: { kind: "rgb", value: second } },
    ],
  });
  const solid: Fill = { kind: "solid", color: { kind: "rgb", value: "123456" } };
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: gradient("111111", "222222", 0) }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { fill: gradient("333333", "444444", 5400000) }),
    createShape("c", "rect", createFrame(4000000, 0, 1000000, 1000000), { fill: solid }),
  );
  ui!.canvas.select(["a", "b", "c"]);
  await frame();
  const fills = () => (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.fill);
  openColorPicker(field("塗りの色"));
  await setField(field("グラデーションの角度(度)"), "45");
  expect(fills()).toEqual([{ ...gradient("111111", "222222", 2700000) }, { ...gradient("333333", "444444", 2700000) }, solid]);
  field("分岐点の色").click();
  pick("アクセント 2");
  await frame();
  const accent = { kind: "theme", value: "accent2", alpha: 40000 };
  expect(fills().slice(0, 2)).toMatchObject([
    { stops: [{ color: accent }, { color: { value: "222222" } }] },
    { stops: [{ color: accent }, { color: { value: "444444" } }] },
  ]);
  // Escape goes back from the color of the stop to the gradient.
  press(colorPickers()[1]!, "Escape");
  expect(colorPickers()).toHaveLength(1);
  expect(document.activeElement).toBe(field("分岐点の色"));
  button("色を逆に").click();
  await frame();
  expect(fills().slice(0, 2)).toMatchObject([
    {
      stops: [
        { position: 0, color: { value: "222222" } },
        { position: 100000, color: accent },
      ],
    },
    {
      stops: [
        { position: 0, color: { value: "444444" } },
        { position: 100000, color: accent },
      ],
    },
  ]);
  expect(fills()[2]).toEqual(solid);
});

it("changes only one setting of several patterns, and keeps the rest and the other fills", async () => {
  const pattern = (preset: "pct50" | "dkHorz", foreground: string, background: string, alpha?: number): Fill => ({
    kind: "pattern",
    preset,
    foreground: { kind: "rgb", value: foreground, ...(alpha ? { alpha } : {}) },
    background: { kind: "rgb", value: background },
  });
  const solid: Fill = { kind: "solid", color: { kind: "rgb", value: "123456" } };
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: pattern("pct50", "111111", "222222") }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { fill: pattern("dkHorz", "333333", "444444", 40000) }),
    createShape("c", "rect", createFrame(4000000, 0, 1000000, 1000000), { fill: solid }),
  );
  ui!.canvas.select(["a", "b", "c"]);
  await frame();
  const fills = () => (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.fill);
  openColorPicker(field("塗りの色"));
  find<HTMLElement>('input[aria-label="線の色"]').click();
  pick("アクセント 2");
  await frame();
  expect(fills()).toEqual([
    { ...pattern("pct50", "111111", "222222"), foreground: { kind: "theme", value: "accent2" } },
    { ...pattern("dkHorz", "333333", "444444"), foreground: { kind: "theme", value: "accent2", alpha: 40000 } },
    solid,
  ]);
  press(colorPickers()[1]!, "Escape");
  button("横線（太）").click();
  await frame();
  expect(fills()).toMatchObject([
    { preset: "dkHorz", background: { value: "222222" } },
    { preset: "dkHorz", background: { value: "444444" } },
    solid,
  ]);
});

it("keeps the color of each run when the opacity of text changes", async () => {
  const style = (value: string) => ({ ...createTextRun("").style, color: { kind: "rgb", value } as const });
  open(
    createTextBox(
      "text",
      createFrame(0, 0, 3000000, 1000000),
      createTextBody([createParagraph([createTextRun("赤", style("FF0000")), createTextRun("青", style("0000FF"))])]),
    ),
  );
  ui!.canvas.select(["text"]);
  await frame();
  field("文字の色").click();
  await slide(50);
  await closePanel();
  const runs = (ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines;
  expect(runs.map((run) => (run as { style: { color: unknown } }).style.color)).toEqual([
    { kind: "rgb", value: "FF0000", alpha: 50000 },
    { kind: "rgb", value: "0000FF", alpha: 50000 },
  ]);
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck.slides[0]!.elements[0]).toMatchObject({
    text: { paragraphs: [{ inlines: [{ style: { color: { value: "FF0000" } } }, { style: { color: { value: "0000FF" } } }] }] },
  });
});

it("offers an opacity for the color of text, and none for a field that takes only a color", async () => {
  open(createTextBox("text", createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("文字")])])));
  ui!.canvas.select(["text"]);
  await frame();
  field("文字の色").click();
  await slide(70);
  await closePanel();
  const run = (ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!;
  expect(run.style.color.alpha).toBe(70000);
  const root = document.createElement("div"),
    input = document.createElement("input");
  input.type = "color";
  input.setAttribute("aria-label", "テーマの色");
  root.append(input);
  document.body.append(root);
  picker = new ColorPicker(root, () => createEmptyDeck().theme);
  input.click();
  expect(document.querySelector('[aria-label="不透明度"]')).toBeNull();
});

it("takes the fill of a cell away right after its opacity changed", async () => {
  const table = createTable("table", createFrame(0, 0, 3000000, 1000000), 1, 1);
  table.cells[0]!.fill = { kind: "solid", color: { kind: "rgb", value: "FF0000" } };
  open(table);
  ui!.canvas.startEditing("table", { cellId: "table.r0c0" });
  ui!.canvas.exitMode("text");
  await frame();
  field("セルの塗りの色").click();
  await slide(30);
  await chooseFillKind(document.querySelector<HTMLElement>('.pg-inspector [aria-label="セルの塗りの色"]')!, "なし");
  const result = ui!.canvas.editor.deck.slides[0]!.elements[0];
  expect(result?.type === "table" && result.cells[0]!.fill).toEqual({ kind: "none" });
});

it("keeps a theme color chosen for table borders as a reference when a border button draws it", async () => {
  const table = createTable("table", createFrame(0, 0, 3000000, 1000000), 1, 1);
  const line = (width: number) => ({
    kind: "solid" as const,
    color: { kind: "rgb" as const, value: "FF0000" },
    width,
    dash: "solid" as const,
  });
  table.cells[0]!.borders = { left: line(12700), right: line(38100), top: line(25400), bottom: line(50800) };
  open(table);
  ui!.canvas.startEditing("table", { cellId: "table.r0c0" });
  ui!.canvas.exitMode("text");
  await frame();
  const borders = () => {
    const result = ui!.canvas.editor.deck.slides[0]!.elements[0]!;
    return result.type === "table" ? result.cells[0]!.borders : undefined;
  };
  const before = borders();
  // 罫線色 sets the line to draw, so choosing a color changes no border.
  field("罫線の色").click();
  pick("アクセント 2");
  await frame();
  expect(borders()).toEqual(before);
  // The pen started as the cell's first line, its top, and only its color changed.
  document.querySelector<HTMLButtonElement>('.pg-inspector [aria-label="罫線の位置"] [aria-label="格子"]')!.click();
  await frame();
  const drawn = { kind: "solid", color: { kind: "theme", value: "accent2" }, width: 25400, dash: "solid" };
  expect(borders()).toEqual({ left: drawn, right: drawn, top: drawn, bottom: drawn });
});

it("opens the gradient of a shape from the bubble, where the opacity is that of a stop", async () => {
  const fill = {
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000" } },
      { position: 100000, color: { kind: "rgb", value: "0000FF" } },
    ],
  } satisfies Fill;
  open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000), { fill }));
  ui!.canvas.select(["shape"]);
  await frame();
  document.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="塗り"]')!.click();
  await slide(50);
  await closePanel();
  expect((ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual({
    ...fill,
    stops: [{ ...fill.stops[0], color: { kind: "rgb", value: "FF0000", alpha: 50000 } }, fill.stops[1]],
  });
});

it("undoes each drag of the opacity on its own", async () => {
  open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const before = ui!.canvas.editor.deck;
  field("塗りの色").click();
  await slide(70, 60);
  await closePanel();
  const first = ui!.canvas.editor.deck;
  field("塗りの色").click();
  await slide(40, 20);
  await closePanel();
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(first);
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(before);
});

it("keeps an opacity just set for several gradients when their color changes", async () => {
  const gradient = (value: string, alpha: number): Fill => ({
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value, alpha } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
    ],
  });
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { fill: gradient("FF0000", 20000) }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { fill: gradient("0000FF", 80000) }),
  );
  ui!.canvas.select(["a", "b"]);
  await frame();
  openColorPicker(field("塗りの色"));
  field("分岐点の色").click();
  await slide(40);
  pick("アクセント 2");
  await frame();
  const fills = (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((el) => el.fill);
  for (const fill of fills) {
    expect(fill.kind).toBe("gradient");
    if (fill.kind !== "gradient") throw new Error("Not a gradient");
    expect(fill.stops[0]!.color).toEqual({ kind: "theme", value: "accent2", alpha: 40000 });
    expect(fill.stops[1]!.color).toEqual({ kind: "rgb", value: "FFFFFF" });
  }
});

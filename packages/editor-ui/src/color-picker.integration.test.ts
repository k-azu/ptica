import { solidLine } from "@ptica/core/engine";
// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Fill,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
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
const button = (label: string) => document.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
const field = (label: string) =>
  document.querySelector<HTMLInputElement>(`:is(.pg-inspector, .pg-color-picker) input[aria-label="${label}"]`)!;

it("テーマ色を参照として適用し、最近使った色を別の設定でも選び、Undoで戻す", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000))]));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  ui.canvas.select(["shape"]);
  field("塗りの色").click();
  button("テーマ色 アクセント 2").click();
  const shape = () => ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(shape().fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent2" } });
  // 線のない図形では、見出しの＋で線を追加してから色を選ぶ。
  button("線を追加").click();
  await new Promise((resolve) => requestAnimationFrame(resolve));
  field("線の色").click();
  expect(button("最近使った色 アクセント 2")).not.toBeNull();
  button("最近使った色 アクセント 2").click();
  expect(shape().line.kind === "solid" && (shape().line as { color: unknown }).color).toEqual({ kind: "theme", value: "accent2" });
  ui.canvas.undo();
  ui.canvas.undo();
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(deck);
});

const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
const slide = (value: number) => {
  const range = field("不透明度");
  range.value = String(value);
  range.dispatchEvent(new Event("input", { bubbles: true }));
};
const closePanel = async () => {
  field("不透明度(%)").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  await frame();
};
function open(...elements: NonNullable<Parameters<typeof createSlide>[1]>) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return { deck, root };
}

it("パネルの不透明度はテーマ参照を保ったまま即時に反映し、開いている間の変更を1回のUndoで戻す", async () => {
  const { deck } = open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const shape = () => ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
  const before = shape().fill;
  const input = field("塗りの色");
  input.click();
  for (const value of [80, 60, 40]) {
    slide(value);
    await frame();
    expect(document.querySelector(".pg-color-picker")).not.toBeNull();
    expect(field("塗りの色")).toBe(input);
  }
  expect(shape().fill).toMatchObject({ kind: "solid", color: { ...(before as { color: object }).color, alpha: 40000 } });
  expect(field("不透明度(%)").value).toBe("40");
  expect(input.parentElement!.querySelector(".pg-color-code")!.textContent).toMatch(/^#[0-9A-F]{6} 40%$/);
  await closePanel();
  expect(field("塗りの色").parentElement!.querySelector(".pg-color-code")!.textContent).toMatch(/ 40%$/);
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(deck);
});

it("keeps the opacity with another color, and has no alpha at 100%", async () => {
  open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const color = () => ((ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).fill as { color: object }).color;
  field("塗りの色").click();
  slide(30);
  button("テーマ色 アクセント 2").click();
  await frame();
  expect(color()).toEqual({ kind: "theme", value: "accent2", alpha: 30000 });
  // The picker stays open for the field that the panel drew again.
  expect(document.querySelector(".pg-color-picker")).not.toBeNull();
  expect(field("塗りの色").getAttribute("aria-expanded")).toBe("true");
  expect(field("不透明度(%)").value).toBe("30");
  slide(100);
  await closePanel();
  expect(color()).toEqual({ kind: "theme", value: "accent2" });
});

it("changes the opacity of the fill from the bubble as one step of Undo", async () => {
  const { deck } = open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const before = ui!.canvas.editor.deck;
  document.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="塗り"]')!.click();
  slide(80);
  slide(35);
  await closePanel();
  expect(((ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).fill as { color: { alpha?: number } }).color.alpha).toBe(35000);
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(before);
  expect(ui!.canvas.editor.deck).toEqual(deck);
});

it("色の違う図形をまとめて選んでも、不透明度だけを変えて色と線の太さを要素ごとに保つ", async () => {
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
  const code = (label: string) => field(label).parentElement!.querySelector(".pg-color-code")!.textContent;
  expect(code("塗りの色")).toBe("混在");
  field("塗りの色").click();
  slide(70);
  slide(40);
  await closePanel();
  expect(shapes().map((shape) => shape.fill)).toEqual([
    { kind: "solid", color: { kind: "rgb", value: "112233", alpha: 40000 } },
    { kind: "solid", color: { kind: "rgb", value: "445566", alpha: 40000 } },
    { kind: "none" },
  ]);
  expect(code("塗りの色")).toBe("混在");
  field("線の色").click();
  slide(60);
  await closePanel();
  expect(shapes().map((shape) => shape.line)).toEqual([
    { ...line("AA0000", 12700), color: { kind: "rgb", value: "AA0000", alpha: 60000 } },
    { ...line("00AA00", 25400), color: { kind: "rgb", value: "00AA00", alpha: 60000 } },
    { kind: "none" },
  ]);
  // 色を選んだときは、これまでどおり全体に同じ色を適用する。
  field("塗りの色").click();
  button("テーマ色 アクセント 2").click();
  await frame();
  expect(shapes()[1]!.fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent2", alpha: 40000 } });
  ui!.canvas.undo();
  ui!.canvas.undo();
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(deck);
});

it("複数選択で線の色や太さを変えても、変えていない項目は要素ごとに保つ", async () => {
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
  button("テーマ色 アクセント 2").click();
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

it("複数選択のグラデーションでは、分岐点の不透明度だけを変えて色と他の塗りを保つ", async () => {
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
  document.querySelectorAll<HTMLElement>(".pg-inspector .pg-gradient-stop")[1]!.focus();
  field("分岐点の色").click();
  slide(30);
  await closePanel();
  const withAlpha = (fill: Fill) => {
    if (fill.kind !== "gradient") throw new Error("グラデーションではありません");
    return { ...fill, stops: [fill.stops[0]!, { ...fill.stops[1]!, color: { ...fill.stops[1]!.color, alpha: 30000 } }] };
  };
  expect((ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.fill)).toEqual([
    withAlpha(gradient("111111", "222222", 0)),
    withAlpha(gradient("333333", "444444", 5400000)),
    solid,
  ]);
});

it("複数選択で色を選んでも、不透明度は要素ごとに保つ", async () => {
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
  button("テーマ色 アクセント 2").click();
  await frame();
  expect(shapes().map((shape) => shape.fill)).toEqual([
    { kind: "solid", color: { kind: "theme", value: "accent2", alpha: 30000 } },
    { kind: "solid", color: { kind: "theme", value: "accent2" } },
  ]);
  field("線の色").click();
  button("テーマ色 アクセント 3").click();
  await frame();
  expect(shapes().map((shape) => (shape.line as { color: unknown }).color)).toEqual([
    { kind: "theme", value: "accent3", alpha: 20000 },
    { kind: "theme", value: "accent3", alpha: 90000 },
  ]);
});

it("色の混ざった文字に色を選んでも、不透明度はランごとに保つ", async () => {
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
  button("テーマ色 アクセント 2").click();
  await frame();
  const runs = (ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines;
  expect(runs.map((run) => run.style.color)).toEqual([
    { kind: "theme", value: "accent2", alpha: 30000 },
    { kind: "theme", value: "accent2", alpha: 80000 },
  ]);
});

it("先頭に線がない複数選択でも、線のある要素の線を編集できる", async () => {
  const solid = { ...solidLine({ kind: "none" }), color: { kind: "rgb", value: "00AA00" } as const, width: 25400 };
  open(
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), { line: { kind: "none" } }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), { line: solid }),
  );
  ui!.canvas.select(["a", "b"]);
  await frame();
  const lines = () => (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((shape) => shape.line);
  field("線の色").click();
  slide(50);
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

it("複数選択のグラデーションでは、角度・分岐点の色・反転を要素ごとに適用し、他の項目と塗りを保つ", async () => {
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
  const angle = field("グラデーションの角度(度)");
  angle.value = "45";
  angle.dispatchEvent(new Event("input", { bubbles: true }));
  angle.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(fills()).toEqual([{ ...gradient("111111", "222222", 2700000) }, { ...gradient("333333", "444444", 2700000) }, solid]);
  field("分岐点の色").click();
  button("テーマ色 アクセント 2").click();
  await frame();
  const accent = { kind: "theme", value: "accent2", alpha: 40000 };
  expect(fills().slice(0, 2)).toMatchObject([
    { stops: [{ color: accent }, { color: { value: "222222" } }] },
    { stops: [{ color: accent }, { color: { value: "444444" } }] },
  ]);
  button("色の順序を反転").click();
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

it("複数選択の柄では、変えた項目だけを要素ごとの柄に重ね、他の塗りを保つ", async () => {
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
  field("前景の色").click();
  button("テーマ色 アクセント 2").click();
  await frame();
  expect(fills()).toEqual([
    { ...pattern("pct50", "111111", "222222"), foreground: { kind: "theme", value: "accent2" } },
    { ...pattern("dkHorz", "333333", "444444"), foreground: { kind: "theme", value: "accent2", alpha: 40000 } },
    solid,
  ]);
  const preset = document.querySelector<HTMLSelectElement>('.pg-inspector select[aria-label="柄"]')!;
  preset.value = "dkHorz";
  preset.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(fills()).toMatchObject([
    { preset: "dkHorz", background: { value: "222222" } },
    { preset: "dkHorz", background: { value: "444444" } },
    solid,
  ]);
});

it("色の混ざった文字の不透明度を変えても、色をランごとに保つ", async () => {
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
  slide(50);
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

it("文字色に不透明度を設定でき、テーマの定義の欄には不透明度を出さない", async () => {
  open(createTextBox("text", createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("文字")])])));
  ui!.canvas.select(["text"]);
  await frame();
  field("文字の色").click();
  slide(70);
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

it("セル背景の不透明度を調整した直後に塗りなしを選ぶ", async () => {
  const { createTable } = await import("@ptica/extension-office/model");
  const table = createTable("table", createFrame(0, 0, 3000000, 1000000), 1, 1);
  table.cells[0]!.fill = { kind: "solid", color: { kind: "rgb", value: "FF0000" } };
  open(table);
  ui!.canvas.startEditing("table", { cellId: "table.r0c0" });
  ui!.canvas.exitMode("text");
  await frame();
  field("セルの塗りの色").click();
  slide(30);
  document.querySelector<HTMLButtonElement>(".pg-color-none")!.click();
  await frame();
  const result = ui!.canvas.editor.deck.slides[0]!.elements[0];
  expect(result?.type === "table" && result.cells[0]!.fill).toEqual({ kind: "none" });
});

it("keeps a theme color chosen for table borders as a reference when a border button draws it", async () => {
  const { createTable } = await import("@ptica/extension-office/model");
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
  button("テーマ色 アクセント 2").click();
  await frame();
  expect(borders()).toEqual(before);
  // The pen started as the cell's first line, its top, and only its color changed.
  document.querySelector<HTMLButtonElement>('.pg-inspector [aria-label="罫線の位置"] [aria-label="格子"]')!.click();
  await frame();
  const drawn = { kind: "solid", color: { kind: "theme", value: "accent2" }, width: 25400, dash: "solid" };
  expect(borders()).toEqual({ left: drawn, right: drawn, top: drawn, bottom: drawn });
});

it("does not make a gradient one color when only the opacity changes in the bubble", async () => {
  const fill: Fill = {
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000" } },
      { position: 100000, color: { kind: "rgb", value: "0000FF" } },
    ],
  };
  open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000), { fill }));
  ui!.canvas.select(["shape"]);
  await frame();
  document.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="塗り"]')!.click();
  slide(50);
  await closePanel();
  expect((ui!.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual(fill);
});

it("パネルを開き直した不透明度変更は前の操作と別のUndoになる", async () => {
  open(createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)));
  ui!.canvas.select(["shape"]);
  await frame();
  const before = ui!.canvas.editor.deck;
  field("塗りの色").click();
  slide(70);
  slide(60);
  await closePanel();
  const first = ui!.canvas.editor.deck;
  field("塗りの色").click();
  slide(40);
  slide(20);
  await closePanel();
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(first);
  ui!.canvas.undo();
  expect(ui!.canvas.editor.deck).toEqual(before);
});

it("複数グラデーションの不透明度を調整した直後に色を選んでも調整を保つ", async () => {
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
  field("分岐点の色").click();
  slide(40);
  button("テーマ色 アクセント 2").click();
  await frame();
  const fills = (ui!.canvas.editor.deck.slides[0]!.elements as ShapeElement[]).map((el) => el.fill);
  for (const fill of fills) {
    expect(fill.kind).toBe("gradient");
    if (fill.kind !== "gradient") throw new Error("グラデーションではありません");
    expect(fill.stops[0]!.color).toEqual({ kind: "theme", value: "accent2", alpha: 40000 });
    expect(fill.stops[1]!.color).toEqual({ kind: "rgb", value: "FFFFFF" });
  }
});

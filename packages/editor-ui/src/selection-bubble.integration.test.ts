// @vitest-environment happy-dom
import { solidLine } from "@ptica/core/engine";
import { chartFromTsv, createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { createVennDiagram } from "@ptica/extension-smartart";
import { afterEach, describe, expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
function setup(options: Partial<StandardEditorOptions> = {}, elements = ELEMENTS()) {
  const deck = createEmptyDeck();
  deck.assets = [{ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 8, pixelHeight: 4 }];
  deck.slides = [createSlide("s", elements)];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck,
    images: { photo: new Uint8Array([137, 80, 78, 71]) },
    sdk: createEditorSdk(officeEditorExtension),
    ...options,
  });
  return root;
}
const ELEMENTS = (): NonNullable<Parameters<typeof createSlide>[1]> => [
  createTextBox("text", createFrame(0, 0, 3000000, 600000), text("本文")),
  createShape("rect", "rect", createFrame(0, 1000000, 1000000, 1000000)),
  createShape("line", "line", createFrame(2000000, 2000000, 1000000, 0), { line: solidLine({ kind: "none" }) }),
  createShape("other", "rect", createFrame(4000000, 3000000, 1000000, 500000)),
  createShape("named", "rect", createFrame(4000000, 1000000, 1000000, 500000), { text: text("名前") }),
  createImage("image", "photo", createFrame(6000000, 1000000, 800000, 400000)),
  createTable("table", createFrame(6000000, 3000000, 2000000, 600000), 2, 2),
  createChart("chart", createFrame(8500000, 1000000, 2000000, 2000000), chartFromTsv("項目\t系列\nA\t1", "bar", "売上")),
  createGroup("group", [
    createShape("g1", "rect", createFrame(8500000, 4000000, 500000, 500000), { text: text("一") }),
    createShape("g2", "rect", createFrame(9500000, 4000000, 500000, 500000), { text: text("二") }),
  ]),
  createVennDiagram("smartart", createFrame(1000000, 4000000, 2000000, 2000000)),
];
const bubble = (root: ParentNode) => root.querySelector<HTMLElement>(".pg-bubble")!;
const button = (root: ParentNode, label: string) => bubble(root).querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
const popover = (root: ParentNode) => root.querySelector<HTMLElement>(".pg-bubble-popover")!;
const field = <T extends HTMLElement = HTMLInputElement>(root: ParentNode, label: string) =>
  popover(root).querySelector<T>(`[aria-label="${label}"]`)!;
const element = (id: string) => ui.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === id) as ShapeElement;
/** The panel and an open popover draw themselves in the frame after a change. */
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
async function change(node: HTMLInputElement | HTMLSelectElement, value?: string | boolean) {
  if (typeof value === "boolean") (node as HTMLInputElement).checked = value;
  else if (value !== undefined) node.value = value;
  node.dispatchEvent(new Event("input", { bubbles: true }));
  node.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
}
const key = (target: Element, name: string, init: KeyboardEventInit = {}) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key: name, bubbles: true, cancelable: true, ...init }));
/** The labels of the controls, with a bar between the groups. */
const labels = (root: ParentNode) =>
  [...bubble(root).querySelectorAll(".pg-bubble-group")]
    .map((group) => [...group.querySelectorAll("button:not([hidden])")].map((node) => node.getAttribute("aria-label")).join(" "))
    .join(" | ");

describe("the controls of each kind of selection", () => {
  const TEXT = "大きさ 太字 斜体 下線 文字の色";
  const kinds: [string, () => void, string][] = [
    ["a shape", () => ui.canvas.select(["named"]), `塗り 線 | ${TEXT} 揃え 箇条書き | 書式のコピー | そのほか`],
    ["a shape without text", () => ui.canvas.select(["rect"]), "塗り 線 | 書式のコピー | そのほか"],
    ["a text box", () => ui.canvas.select(["text"]), `${TEXT} 揃え 箇条書き | 塗り 線 | 書式のコピー | そのほか`],
    ["text that is edited", () => ui.canvas.startEditing("named"), `${TEXT} 揃え 箇条書き | そのほか`],
    ["an image", () => ui.canvas.select(["image"]), "画像を差し替え 切り抜き | 線 | 代替テキスト | 書式のコピー | そのほか"],
    ["an image that is cropped", () => ui.canvas.startCropping("image"), "枠いっぱいに表示 画像全体を表示 | 完了"],
    ["a table", () => ui.canvas.select(["table"]), `セルの塗り 罫線 | ${TEXT} 揃え | 行と列 | 書式のコピー | そのほか`],
    [
      "cells",
      () => ui.canvas.selectCells({ tableId: "table", anchor: "table.r0c0", focus: "table.r0c1" }),
      `セルの塗り 罫線 | ${TEXT} 揃え | 行と列 セルを結合 | 書式のコピー | そのほか`,
    ],
    ["a chart", () => ui.canvas.select(["chart"]), "グラフの種類 データを編集 | そのほか"],
    ["a line", () => ui.canvas.select(["line"]), "色 太さ 種類 | 始点 終点 | つなぎ方 | 書式のコピー | そのほか"],
    ["several shapes", () => ui.canvas.select(["rect", "named"]), "整列 グループ化 | 塗り 線 | 書式のコピー | そのほか"],
    ["several with text", () => ui.canvas.select(["text", "named"]), `整列 グループ化 | 塗り 線 | ${TEXT} | 書式のコピー | そのほか`],
    ["a shape and a table", () => ui.canvas.select(["rect", "table"]), "整列 グループ化 | 書式のコピー | そのほか"],
    ["a group", () => ui.canvas.select(["group"]), "グループ解除 整列 | そのほか"],
    ["a SmartArt group", () => ui.canvas.select(["smartart"]), "項目を編集 | そのほか"],
  ];
  it.each(kinds)("has those of %s", { timeout: HEAVY_TEST_TIMEOUT }, async (_name, select, expected) => {
    const root = setup();
    select();
    await frame();
    expect(bubble(root).hidden).toBe(false);
    expect(labels(root)).toBe(expected);
    ui.canvas.exitMode();
    ui.canvas.select([]);
    expect(bubble(root).hidden).toBe(true);
  });

  it("takes the format of a SmartArt item from its group", () => {
    const root = setup();
    const { children } = ui.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === "smartart") as { children: { id: string }[] };
    const inner = children.map(({ id }) => {
      ui.canvas.select([id]);
      return labels(root);
    });
    expect(inner.some((names) => !names.includes("塗り"))).toBe(true);
  });

  it("has none where the host shows no bubble", () => {
    const root = setup({ selectionBubble: false });
    ui.canvas.select(["rect"]);
    expect(bubble(root)).toBeNull();
  });
});

it("formats the text, and shows the values that hold", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["text"]);
  const run = () => element("text").text!.paragraphs[0]!.inlines[0];
  const bold = button(root, "太字");
  expect([bold.title, bold.getAttribute("aria-pressed")]).toEqual(["太字　Ctrl+B", "false"]);
  bold.click();
  button(root, "下線").click();
  expect(run()).toMatchObject({ style: { bold: true, underline: "single" } });
  // The button stays the same, and with it the focus and the pointer on it.
  expect([button(root, "太字") === bold, bold.getAttribute("aria-pressed")]).toEqual([true, "true"]);

  button(root, "大きさ").click();
  await change(field(root, "文字の大きさ(pt)"), "10.5");
  expect(run()).toMatchObject({ style: { size: 1050 } });
  expect([button(root, "大きさ").textContent, field(root, "文字の大きさ(pt)").value]).toEqual(["10.5", "10.5"]);
  await change(field(root, "文字の大きさ(pt)"), "9999");
  expect(popover(root).querySelector(".pg-field-problem")).not.toBeNull();
  expect(run()).toMatchObject({ style: { size: 1050 } });
  [...popover(root).querySelectorAll<HTMLButtonElement>("[role=option]")].find((node) => node.textContent === "24")!.click();
  expect(run()).toMatchObject({ style: { size: 2400 } });

  button(root, "揃え").click();
  field(root, "右揃え").click();
  await frame();
  field(root, "下端揃え").click();
  await frame();
  expect(element("text").text).toMatchObject({ anchor: "bottom", paragraphs: [{ align: "right" }] });
  expect(field(root, "右揃え").getAttribute("aria-checked")).toBe("true");
  expect(button(root, "揃え").title).toContain("右揃え");

  button(root, "箇条書き").click();
  field(root, "番号の箇条書き").click();
  await frame();
  field(root, "箇条書きの階層を下げる").click();
  expect(element("text").text!.paragraphs[0]).toMatchObject({ bullet: { kind: "number" }, level: 1 });
});

it("changes the fill and the line, and takes them away", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["rect"]);
  const swatch = (label: string) => button(root, label).querySelector<HTMLElement>(".pg-bubble-swatch")!;
  button(root, "塗り").click();
  root.querySelector<HTMLButtonElement>(".pg-color-picker .pg-color-none")!.click();
  expect(element("rect").fill).toEqual({ kind: "none" });
  expect([swatch("塗り").dataset.none, button(root, "塗り").title]).toEqual(["true", "塗り（塗りなし）"]);
  // The picker is still open, and shows what holds.
  expect(root.querySelector(".pg-color-none")!.getAttribute("aria-pressed")).toBe("true");
  root.querySelector<HTMLButtonElement>('[aria-label="テーマ色 アクセント 2"]')!.click();
  expect(element("rect").fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent2" } });
  expect(swatch("塗り").dataset.none).toBeUndefined();
  expect(root.querySelector(".pg-color-none")!.getAttribute("aria-pressed")).toBe("false");

  button(root, "線").click();
  await change(field(root, "線の色"), "#445566");
  await change(field(root, "線の太さ(pt)"), "3");
  await change(field<HTMLSelectElement>(root, "線の種類の値"), "dash");
  expect(element("rect").line).toMatchObject({ kind: "solid", color: { value: "445566" }, width: 38100, dash: "dash" });
  await change(field(root, "線なし"), true);
  expect(element("rect").line).toEqual({ kind: "none" });
  expect(button(root, "線").title).toBe("線（線なし）");
});

it("changes the ends, the dash, the width and the path of a line", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["line"]);
  const choose = async (label: string, option: string) => {
    button(root, label).click();
    [...popover(root).querySelectorAll<HTMLButtonElement>("[role=option]")].find((node) => node.textContent === option)!.click();
    await frame();
    expect(popover(root).querySelector('[aria-selected="true"]')?.textContent, label).toBe(option);
  };
  await choose("始点", "丸");
  await choose("終点", "三角");
  await choose("種類", "破線");
  await choose("太さ", "3");
  await choose("つなぎ方", "折れ線");
  expect(element("line")).toMatchObject({
    routing: "elbow",
    line: { headEnd: { type: "oval" }, tailEnd: { type: "triangle" }, dash: "dash", width: 38100 },
  });
  expect([button(root, "太さ").textContent, button(root, "つなぎ方").textContent]).toEqual(["3 pt", "折れ線"]);
  expect(button(root, "終点").title).toBe("終点（三角）");
});

it("says that values differ, and gives all of them the one that is set", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const solid = (value: string) => ({ kind: "solid", color: { kind: "rgb", value } }) as const;
  const line = (width: number) => ({ ...solidLine({ kind: "none" }), width });
  const styled = (style: object) => createTextBody([createParagraph([createTextRun("文字", style)])]);
  const root = setup({}, [
    createShape("a", "rect", createFrame(0, 0, 1000000, 1000000), {
      fill: solid("112233"),
      line: line(12700),
      text: styled({ size: 1200, bold: true }),
    }),
    createShape("b", "rect", createFrame(2000000, 0, 1000000, 1000000), {
      fill: solid("445566"),
      line: line(25400),
      text: styled({ size: 2400 }),
    }),
  ]);
  ui.canvas.select(["a", "b"]);
  for (const label of ["塗り", "線", "太字"]) expect(button(root, label).title, label).toContain("混在");
  expect([button(root, "大きさ").textContent, button(root, "太字").getAttribute("aria-pressed")]).toEqual(["混在", "mixed"]);
  // The swatch shows the first two colors.
  const paint = button(root, "塗り").querySelector<HTMLElement>(".pg-bubble-paint")!.style.background;
  expect(paint).toMatch(/17,? 34,? 51.*68,? 85,? 102/);

  button(root, "太字").click();
  button(root, "大きさ").click();
  expect([field(root, "文字の大きさ(pt)").value, field(root, "文字の大きさ(pt)").placeholder]).toEqual(["", "混在"]);
  await change(field(root, "文字の大きさ(pt)"), "18");
  button(root, "線").click();
  expect([field(root, "線の太さ(pt)").value, field(root, "線の太さ(pt)").placeholder]).toEqual(["", "混在"]);
  await change(field(root, "線の太さ(pt)"), "4");
  for (const id of ["a", "b"])
    expect(element(id)).toMatchObject({
      line: { width: 50800 },
      text: { paragraphs: [{ inlines: [{ style: { bold: true, size: 1800 } }] }] },
    });
  // Only what was set is the same now.
  expect([element("a").fill, element("b").fill]).toEqual([solid("112233"), solid("445566")]);
  expect(button(root, "大きさ").textContent).toBe("18");
});

it("tells why a control does nothing, and a press on it changes nothing", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const root = setup();
  ui.canvas.selectCells({ tableId: "table", anchor: "table.r0c0", focus: "table.r0c0" });
  const merge = button(root, "セルを結合");
  expect([merge.getAttribute("aria-disabled"), merge.title]).toEqual(["true", "セルを結合（2つ以上のセルを選んでください）"]);
  const before = ui.canvas.editor.deck;
  merge.click();
  expect([ui.canvas.editor.deck, ui.notice]).toEqual([before, undefined]);

  ui.canvas.selectCells({ tableId: "table", anchor: "table.r0c0", focus: "table.r1c0" });
  button(root, "セルを結合").click();
  button(root, "結合を解除").click();
  button(root, "行と列").click();
  const items = [...popover(root).querySelectorAll<HTMLButtonElement>('[role="menuitem"]')];
  // An action closes the menu.
  items.find((node) => node.textContent === "行を削除")!.click();
  expect(popover(root).dataset.open).toBeUndefined();
  button(root, "行と列").click();
  const last = [...popover(root).querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((node) => node.textContent === "行を削除")!;
  expect([last.getAttribute("aria-disabled"), last.title]).toEqual(["true", "行を削除（最後の1行は削除できません）"]);
});

it("copies the format once with a press and until Escape with two", () => {
  const root = setup();
  ui.canvas.select(["rect"]);
  const brush = button(root, "書式のコピー");
  brush.click();
  expect([ui.canvas.state.brush, brush.getAttribute("aria-pressed")]).toEqual(["once", "true"]);
  brush.click();
  expect(ui.canvas.state.brush).toBeNull();
  brush.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
  expect(ui.canvas.state.brush).toBe("sticky");
});

it("opens the menu of the selection from そのほか, and closes it with another press", () => {
  const root = setup();
  ui.canvas.select(["rect"]);
  const more = button(root, "そのほか");
  more.click();
  const menu = () => root.querySelector(".pg-context-menu");
  const names = [...menu()!.querySelectorAll('[role="menuitem"]')].map((node) => node.firstChild!.textContent);
  expect(names).toEqual(expect.arrayContaining(["複製", "削除", "重なり順"]));
  expect(more.getAttribute("aria-expanded")).toBe("true");
  more.dispatchEvent(new MouseEvent("pointerdown", { bubbles: true }));
  more.click();
  expect([menu(), more.getAttribute("aria-expanded")]).toEqual([null, "false"]);
});

it("moves with the arrows, and Escape goes back one step at a time", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["rect"]);
  const canvas = root.querySelector<HTMLElement>(".pg-canvas")!;
  canvas.focus();
  key(canvas, "F10", { altKey: true });
  const active = () => document.activeElement!;
  const name = () => active().getAttribute("aria-label");
  expect(name()).toBe("塗り");
  const tip = bubble(root).querySelector<HTMLElement>(".pg-bubble-tip")!;
  const visited: (string | null)[] = [];
  for (const press of ["ArrowRight", "End", "ArrowRight", "ArrowLeft", "Home"]) {
    key(active(), press);
    visited.push(name());
  }
  expect(visited).toEqual(["線", "そのほか", "塗り", "そのほか", "塗り"]);
  expect([tip.hidden, tip.textContent]).toEqual([false, "塗り"]);
  // One stop for Tab, which the arrows move.
  expect([...bubble(root).querySelectorAll("button")].filter((node) => node.tabIndex === 0).map((node) => node.dataset.control)).toEqual([
    "fill",
  ]);
  key(active(), "ArrowRight");
  key(active(), "ArrowDown");
  expect(popover(root).contains(active())).toBe(true);
  // The arrows and Delete mean the field, not the shape.
  const before = ui.canvas.editor.deck;
  for (const press of ["ArrowLeft", "Delete"]) key(active(), press);
  expect(ui.canvas.editor.deck).toBe(before);
  key(active(), "Escape");
  expect([name(), popover(root).dataset.open]).toEqual(["線", undefined]);
  key(active(), "Escape");
  expect([active(), tip.hidden, ui.canvas.state.selection]).toEqual([canvas, true, ["rect"]]);

  // Without a bubble the key is not taken.
  ui.canvas.select([]);
  canvas.focus();
  expect(key(canvas, "F10", { altKey: true })).toBe(true);
});

it("shows the controls that an extension declares, and tells it of a choice", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup({ inspector: "closed" } as Partial<StandardEditorOptions>);
  ui.canvas.select(["chart"]);
  expect(button(root, "グラフの種類").textContent).toBe("棒グラフ");
  button(root, "グラフの種類").click();
  [...popover(root).querySelectorAll<HTMLButtonElement>("[role=option]")].find((node) => node.textContent === "折れ線グラフ")!.click();
  await frame();
  expect(element("chart")).toMatchObject({ data: { kind: "line" } });
  expect(button(root, "グラフの種類").textContent).toBe("折れ線グラフ");
  // Editing the data shows its tab, also when the panel is closed.
  if (root.dataset.inspectorCollapsed !== "true") root.querySelector<HTMLButtonElement>(".pg-panel-toggle")!.click();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  button(root, "データを編集").click();
  await frame();
  expect(root.dataset.inspectorCollapsed).not.toBe("true");
  expect(root.querySelector('.pg-inspector [role="tab"][aria-selected="true"].pg-inspector-tab')!.textContent).toBe("データ");
});

it("sets the width and the length of each arrow apart, and keeps them through a PPTX", async () => {
  const root = setup({}, [createShape("line", "line", createFrame(2000000, 2000000, 1000000, 0))]);
  ui.canvas.select(["line"]);
  const inspector = root.querySelector(".pg-inspector")!;
  const select = (label: string) => inspector.querySelector<HTMLSelectElement>(`[aria-label="${label}"]`)!;
  expect(select("終点の矢印の大きさの値")).toBeNull();
  await change(select("終点の矢印の値"), "triangle");
  const tail = select("終点の矢印の大きさの値");
  expect(tail.options).toHaveLength(9);
  expect(tail.value).toBe("med-med");
  await change(tail, "lg-sm");
  await change(select("始点の矢印の値"), "arrow");
  await change(select("始点の矢印の大きさの値"), "sm-lg");
  const expected = { headEnd: { type: "arrow", width: "sm", length: "lg" }, tailEnd: { type: "triangle", width: "lg", length: "sm" } };
  expect(element("line").line).toMatchObject(expected);
  const reopened = importPptx((await exportPptx(ui.canvas.editor.deck)).data);
  expect(reopened.deck.slides[0]!.elements[0]).toMatchObject({ line: expected });
});

it("配置のアイコンで、1個はスライドに、複数は選択要素どうしで揃える", async () => {
  const root = setup();
  const action = (label: string) => root.querySelector<HTMLButtonElement>(`.pg-inspector button[aria-label="${label}"]`)!;
  ui.canvas.select(["other"]);
  expect(action("左右に等間隔")).toBeNull();
  action("スライドの右端に揃える").click();
  expect(element("other").frame.x).toBe(ui.canvas.editor.deck.slideSize.cx - 1000000);
  ui.canvas.select(["rect", "other"]);
  action("上端に揃える").click();
  expect(element("other").frame.y).toBe(1000000);
  ui.canvas.select(["rect", "line", "other"]);
  expect(action("左右に等間隔")).not.toBeNull();
});

it("位置とサイズ・余白は短い記号で並べても、正式な名前で操作できる", () => {
  const root = setup();
  ui.canvas.select(["text"]);
  const inspector = root.querySelector(".pg-inspector")!;
  const x = inspector.querySelector<HTMLInputElement>('[aria-label="位置X(cm)"]')!;
  expect(x.closest("label")!.querySelector(".pg-field-prefix")!.textContent).toBe("X");
  expect(x.closest("label")!.title).toBe("位置X(cm)");
  const box = inspector.querySelector('[role="group"][aria-label="テキストの余白(pt)"]')!;
  expect([...box.querySelectorAll("input")].map((input) => input.getAttribute("aria-label"))).toEqual([
    "上余白(pt)",
    "左余白(pt)",
    "右余白(pt)",
    "下余白(pt)",
  ]);
  expect(inspector.querySelector('.pg-toggle [aria-label="太字"]')).not.toBeNull();
  expect(inspector.querySelector('.pg-toggle [aria-label="左右反転"]')).not.toBeNull();
});

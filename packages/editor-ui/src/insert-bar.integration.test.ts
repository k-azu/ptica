// @vitest-environment happy-dom
import { createEmptyDeck, createSlide } from "@ptica/core/app-api";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import type { EditorUiExtension } from "./extensions.ts";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

const kinds = {
  id: "test:kinds",
  label: "Kinds",
  toolbarMenus: [
    {
      label: "グラフ",
      icon: "chart",
      columns: 3,
      first: 2,
      items: [
        ["bar", "棒"],
        ["line", "折れ線"],
        ["radar", "レーダー"],
      ],
      picture: (value, doc) => doc.createTextNode(`(${value})`),
      insert: (value, { canvas }) => canvas.place({ kind: "table", rows: 1, columns: value.length }),
    },
  ],
} as const satisfies EditorUiExtension;
const card = (label: string, available = true): EditorUiExtension => ({
  id: `test:${label}`,
  label,
  insert: { label, available: () => available, run: ({ canvas }) => canvas.place({ kind: "text" }) },
});

function open(extensions: readonly EditorUiExtension[] = [], options: Partial<StandardEditorOptions> = {}) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk({ id: "test", ui: extensions }), ...options });
}
const tools = () => [...root.querySelectorAll<HTMLButtonElement>(".pg-toolbar > button:not([hidden])")];
const tool = (name: string) => tools().find((button) => button.getAttribute("aria-label") === name)!;
const popover = () => root.querySelector<HTMLElement>(".pg-insert-popover");
const button = (name: string, within: Element = popover()!) =>
  [...within.querySelectorAll<HTMLElement>("button, [role=option]")].find(
    (node) => (node.getAttribute("aria-label") ?? node.textContent) === name,
  )!;
const press = (key: string, target: Element = document.activeElement!) =>
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }));
const elements = () => ui.canvas.editor.deck.slides[0]!.elements;

it("names each tool beside its picture, and says which of them open something", () => {
  open([kinds, card("カード")]);
  expect(tools().map((node) => [node.getAttribute("aria-label"), node.textContent, node.getAttribute("aria-haspopup")])).toEqual([
    ["テキストを挿入", "テキスト", null],
    ["図形を挿入", "図形", "dialog"],
    ["画像を挿入", "画像", null],
    ["表を挿入", "表", "dialog"],
    ["グラフを挿入", "グラフ", "dialog"],
    ["そのほか", "", "menu"],
  ]);
  expect(tools().every((node) => node.title.startsWith(node.getAttribute("aria-label")!))).toBe(true);
  expect(tools().map((node) => node.querySelector(".pg-toolbar-chevron") !== null)).toEqual([false, true, false, true, true, false]);
});

it("is one stop for Tab, in which the arrows move", () => {
  open([kinds]);
  const stops = () => tools().flatMap((node, index) => (node.tabIndex === 0 ? [index] : []));
  expect(stops()).toEqual([0]);
  tools()[0]!.focus();
  press("ArrowRight");
  expect([stops(), document.activeElement === tools()[1]]).toEqual([[1], true]);
  press("End");
  press("ArrowRight");
  expect(stops()).toEqual([0]);
  press("ArrowLeft");
  expect(stops()).toEqual([4]);
  press("ArrowDown");
  expect(popover()!.getAttribute("aria-label")).toBe("グラフを挿入");
});

it("shows the tool that the person has, and takes it away again with a second press", () => {
  open();
  tool("テキストを挿入").click();
  expect(tools().map((node) => node.getAttribute("aria-pressed"))).toEqual(["true", null, "false", null]);
  expect(elements()).toHaveLength(0);
  tool("テキストを挿入").click();
  expect([ui.canvas.state.mode.kind, tool("テキストを挿入").getAttribute("aria-pressed")]).toEqual(["select", "false"]);
  tool("テキストを挿入").click();
  press("Enter");
  expect(elements()).toHaveLength(1);
  expect(tool("テキストを挿入").getAttribute("aria-pressed")).toBe("false");
});

it("makes a table of the size chosen in the grid, with the pointer or the arrows", () => {
  open();
  tool("表を挿入").click();
  const size = () => popover()!.querySelector(".pg-table-size")!.textContent;
  expect([size(), document.activeElement!.getAttribute("aria-label")]).toEqual(["3行 × 3列", "3行 × 3列"]);
  press("ArrowRight");
  press("ArrowUp");
  expect([size(), popover()!.querySelectorAll("[data-on]").length]).toEqual(["2行 × 4列", 8]);
  button("4行 × 5列").dispatchEvent(new PointerEvent("pointermove", { bubbles: true }));
  expect([size(), popover()!.querySelectorAll("[data-on]").length]).toEqual(["4行 × 5列", 20]);
  button("4行 × 5列").click();
  expect([popover(), tool("表を挿入").getAttribute("aria-pressed")]).toEqual([null, "true"]);
  press("Enter");
  expect(elements()).toMatchObject([{ type: "table", rows: { length: 4 }, columns: { length: 5 } }]);
});

it("takes a larger table by its numbers, and says what is wrong with one", () => {
  open();
  tool("表を挿入").click();
  button("行数と列数を入力").click();
  const field = (name: string) => popover()!.querySelector<HTMLInputElement>(`[aria-label="${name}"]`)!;
  expect(document.activeElement).toBe(field("行数"));
  const type = (name: string, value: string) => {
    field(name).value = value;
    field(name).dispatchEvent(new Event("input", { bubbles: true }));
  };
  type("行数", "12");
  type("列数", "0");
  press("Enter", field("行数"));
  expect([field("列数").getAttribute("aria-invalid"), document.activeElement === field("列数")]).toEqual(["true", true]);
  expect(ui.canvas.state.mode.kind).toBe("select");
  type("列数", "9");
  press("Enter", field("列数"));
  press("Enter");
  expect(elements()).toMatchObject([{ type: "table", rows: { length: 12 }, columns: { length: 9 } }]);
});

it("offers the first things of a menu by their pictures, and the others when the person asks", () => {
  open([kinds]);
  tool("グラフを挿入").click();
  const names = () => [...popover()!.querySelectorAll("[role=option]")].map((node) => node.textContent);
  expect(names()).toEqual(["(bar)棒", "(line)折れ線"]);
  button("ほかの種類").click();
  expect(names()).toEqual(["(bar)棒", "(line)折れ線", "(radar)レーダー"]);
  expect(popover()!.contains(document.activeElement)).toBe(true);
  expect(button("ほかの種類")).toBeUndefined();
  popover()!.querySelectorAll<HTMLElement>("[role=option]")[2]!.click();
  expect([popover(), ui.canvas.state.mode]).toMatchObject([null, { kind: "place", tool: "table" }]);
});

it("gathers what the extensions insert in one menu, which is there only for something to insert", () => {
  open([card("甲"), card("乙", false), card("丙")]);
  tool("そのほか").click();
  const items = () => [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].map((node) => node.textContent);
  expect(items()).toEqual(["甲", "丙"]);
  root.querySelector<HTMLElement>('[role="menuitem"]')!.click();
  expect(ui.canvas.state.mode).toMatchObject({ kind: "place" });
  ui.dispose();
  document.body.replaceChildren();
  open([card("乙", false)]);
  expect(tool("そのほか")).toBeUndefined();
  expect(root.querySelector<HTMLElement>(".pg-toolbar-separator")!.hidden).toBe(true);
  ui.dispose();
  document.body.replaceChildren();
  open([card("甲"), card("丙")], { toolbarInsertions: ["test:丙"] });
  tool("そのほか").click();
  expect(items()).toEqual(["丙"]);
});

it("closes what a tool opened with Escape or a second press, and goes back to the tool", () => {
  open();
  for (const name of ["図形を挿入", "表を挿入"]) {
    tool(name).click();
    expect([popover() !== null, tool(name).getAttribute("aria-expanded")]).toEqual([true, "true"]);
    press("Escape");
    expect([popover(), document.activeElement === tool(name)]).toEqual([null, true]);
    tool(name).click();
    tool(name).click();
    expect(popover()).toBeNull();
  }
});

it("opens the shapes with an empty search each time", () => {
  open();
  const search = () => popover()!.querySelector<HTMLInputElement>("input[type=search]")!;
  tool("図形を挿入").click();
  expect(document.activeElement).toBe(search());
  search().value = "楕円";
  search().dispatchEvent(new Event("input"));
  expect(popover()!.querySelectorAll("[data-shape]")).toHaveLength(1);
  press("Escape");
  tool("図形を挿入").click();
  expect([search().value, popover()!.querySelectorAll("[data-shape]").length > 5]).toEqual(["", true]);
});

it("remembers a shape once it is on the slide", () => {
  open();
  const recent = () => {
    tool("図形を挿入").click();
    const [heading] = popover()!.querySelectorAll("h3");
    return heading!.textContent === "最近使った図形" ? button("楕円を挿入").title : "";
  };
  tool("図形を挿入").click();
  button("楕円を挿入").click();
  press("Escape");
  expect(recent()).toBe("");
  button("楕円を挿入").click();
  press("Enter");
  expect(elements()).toHaveLength(1);
  expect(recent()).toBe("楕円　O");
});

// @vitest-environment happy-dom
import { locateElement, setElementFrame } from "@ptica/core/engine";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
  type TableElement,
} from "@ptica/extension-office/model";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { colorPickers, nextFrame as frame, openPopover, setField } from "../../../tests/fixtures/panel.ts";
import { createEditorSdk } from "./editor-sdk.ts";
import { InspectorIssues, InspectorScopeBar, PropertyFields } from "./index.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  ui = undefined;
  document.body.replaceChildren();
});
const text = (s: string) => createTextBody([createParagraph([createTextRun(s)])]);

it("names the path to what is edited, marks its place, and tells which one was pressed", () => {
  const selected = vi.fn();
  const bar = new InspectorScopeBar(document, selected);
  const group = { scope: "element", label: "グループ", elementId: "g" } as const;
  bar.update([
    { scope: "document", label: "文書" },
    { scope: "slide", label: "スライド2" },
    group,
    { scope: "element", label: "図形", current: true },
  ]);
  const buttons = [...bar.element.querySelectorAll<HTMLButtonElement>("button")];
  expect(buttons.map((b) => b.textContent)).toEqual(["文書", "スライド2", "グループ", "図形"]);
  expect(buttons.map((b) => b.getAttribute("aria-current"))).toEqual([null, null, null, "page"]);
  buttons[2]!.click();
  expect(selected).toHaveBeenCalledWith(group);
});

it("shortens the path from the left until it fits, and keeps the full names for a screen reader", async () => {
  const bar = new InspectorScopeBar(document, vi.fn());
  document.body.append(bar.element);
  const list = bar.element.querySelector("ol")!;
  // happy-dom has no layout: a letter is 10 wide here.
  Object.defineProperty(list, "scrollWidth", { get: () => (list.textContent ?? "").length * 10 });
  Object.defineProperty(bar.element, "clientWidth", { value: 130 });
  bar.update([
    { scope: "document", label: "文書" },
    { scope: "slide", label: "スライド12" },
    { scope: "element", label: "グループ", elementId: "g" },
    { scope: "element", label: "テキスト", current: true },
  ]);
  await frame();
  const buttons = [...bar.element.querySelectorAll("button")];
  expect(buttons.map((b) => b.textContent)).toEqual(["…", "…", "グループ", "テキスト"]);
  expect(buttons.map((b) => b.getAttribute("aria-label"))).toEqual(["文書", "スライド12", null, null]);
});

it("shows one problem in one line with what corrects it, and the others on a press", () => {
  const strip = new InspectorIssues(document);
  document.body.append(strip.element);
  expect(strip.element.hidden).toBe(true);
  const run = vi.fn();
  const first = { key: "a", severity: "error", message: "はみ出し", actions: [{ label: "直す", run }] } as const;
  strip.update([first]);
  expect(strip.element.hidden).toBe(false);
  expect(strip.element.querySelector(".pg-issues-others")).toBeNull();
  strip.element.querySelector("button")!.click();
  expect(run).toHaveBeenCalled();
  strip.update([first, { key: "b", severity: "warning", message: "読めない", actions: [] }]);
  const messages = () => [...strip.element.querySelectorAll(".pg-issue-message")].map((node) => node.textContent);
  const others = () => strip.element.querySelector<HTMLButtonElement>(".pg-issues-others")!;
  expect([messages(), others().textContent]).toEqual([["はみ出し"], "ほか1件"]);
  others().focus();
  others().click();
  expect(messages()).toEqual(["はみ出し", "読めない"]);
  // They stay in view while the document changes, until one is left.
  strip.update([first, { key: "b", severity: "warning", message: "まだ読めない", actions: [] }]);
  expect(messages()).toEqual(["はみ出し", "まだ読めない"]);
  expect(document.activeElement).toBe(others());
  strip.update([first]);
  expect(messages()).toEqual(["はみ出し"]);
});

/** A slide with so many elements that it is checked in parts. Only the first element is outside the slide. */
function largeEditor() {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createShape("outside", "rect", createFrame(-200000, 0, 500000, 500000)),
      ...Array.from({ length: 80 }, (_, i) => createShape(`e${i}`, "rect", createFrame(0, 0, 100000, 100000))),
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return root;
}
const settled = async () => {
  for (let i = 0; i < 50; i++) await new Promise((resolve) => setTimeout(resolve, 0));
};

/** Selects an element, changes the slide and gives up the selection, so that the slide has to be checked again. */
function changeSlide() {
  ui!.canvas.select(["e0"]);
  ui!.canvas.execute([{ type: "deleteElement", elementId: "e79" }], "Delete");
  ui!.canvas.select([]);
}

it("checks a slide with many elements in parts after the change, and then shows what it found", async () => {
  const root = largeEditor();
  await settled();
  expect(root.querySelector(".pg-issue")?.textContent).toContain("スライドの外にはみ出しています");
  changeSlide();
  // The change itself does not wait for a check of every element.
  expect(root.querySelector(".pg-issue")).toBeNull();
  await settled();
  expect(root.querySelector(".pg-issue")?.textContent).toContain("スライドの外にはみ出しています");
});

it("does not show the result of the slide for an element that was selected during the check", async () => {
  const root = largeEditor();
  await settled();
  changeSlide();
  ui!.canvas.select(["e1"]);
  await settled();
  expect(root.querySelector(".pg-issue")).toBeNull();
});

it("checks the new document when it changed during the check", async () => {
  const root = largeEditor();
  await settled();
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide(
      "s",
      Array.from({ length: 80 }, (_, i) => createShape(`n${i}`, "rect", createFrame(0, 0, 100000, 100000))),
    ),
  ];
  ui!.replaceDocument(deck, {});
  await settled();
  expect(root.querySelector(".pg-issue")).toBeNull();
});

it("does not go on with the check after the editor was disposed", async () => {
  const root = largeEditor();
  await settled();
  changeSlide();
  ui!.dispose();
  ui = undefined;
  await settled();
  expect(root.querySelector(".pg-issue")).toBeNull();
});

function editor(options: Partial<ConstructorParameters<typeof StandardEditor>[1]> = {}) {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("a", createFrame(0, 0, 3000000, 600000), text("本文")),
      createTextBox("b", createFrame(0, 1000000, 3000000, 600000), text("別")),
      createShape("rect", "rect", createFrame(0, 2000000, 1000000, 1000000)),
      createTable("table", createFrame(3500000, 0, 3000000, 1000000), 2, 2),
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, ...options });
  return root;
}
const shape = (id: string) => ui!.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === id) as ShapeElement;

it("puts the path and the problems where the host wants them, or leaves them out", () => {
  const scopeHost = document.createElement("div"),
    issuesHost = document.createElement("div");
  document.body.append(scopeHost, issuesHost);
  const root = editor({ inspector: { scopeBar: scopeHost, issues: issuesHost } });
  ui!.canvas.select(["a"]);
  expect(scopeHost.querySelector(".pg-scope-bar")).not.toBeNull();
  expect(issuesHost.querySelector(".pg-issues")).not.toBeNull();
  expect(root.querySelector(".pg-properties .pg-scope-bar")).toBeNull();
  ui!.dispose();
  const hidden = editor({ inspector: { scopeBar: false, issues: false } });
  ui!.canvas.select(["a"]);
  expect(hidden.querySelector(".pg-scope-bar")).toBeNull();
  expect(hidden.querySelector(".pg-issues")).toBeNull();
});

it("moves an element from outside the slide into it by the button of the problem", async () => {
  const root = editor();
  ui!.canvas.editor.transact({
    operations: [{ type: "setElementProps", elementId: "rect", props: { frame: createFrame(-500000, 2000000, 1000000, 1000000) } }],
  });
  ui!.canvas.select(["rect"]);
  const issue = root.querySelector<HTMLElement>(".pg-issue")!;
  expect(issue.textContent).toContain("スライドの外にはみ出しています");
  issue.querySelector<HTMLButtonElement>("button")!.click();
  await frame();
  expect(shape("rect").frame.x).toBe(0);
  expect(root.querySelector(".pg-issue")).toBeNull();
});

it("takes away the line and the fill by the color field, and brings them back by it", async () => {
  const root = editor();
  ui!.canvas.select(["rect"]);
  const field = (label: string) => root.querySelector<HTMLInputElement>(`.pg-properties [aria-label="${label}"]`)!;
  const section = (id: string) => root.querySelector<HTMLElement>(`.pg-properties [data-section="${id}"]`)!;
  // Without a line there is nothing else to set of it.
  expect([field("線の太さ(pt)"), section("line").querySelector(".pg-section-value")!.textContent]).toEqual([null, "なし"]);
  openPopover(field("線の色")).querySelector<HTMLButtonElement>('[aria-label="テーマの色"] [role="radio"]')!.click();
  await frame();
  expect(shape("rect").line.kind).toBe("solid");
  expect(field("線の太さ(pt)")).not.toBeNull();
  const kind = (name: string) =>
    [...openPopover(field("塗りの色")).querySelectorAll<HTMLElement>('[role="radio"]')].find((tab) => tab.textContent === name)!;
  kind("なし").click();
  await frame();
  expect(shape("rect").fill).toEqual({ kind: "none" });
  expect(section("fill").querySelector(".pg-section-value")!.textContent).toBe("なし");
  expect(colorPickers()).toHaveLength(1);
  kind("単色").click();
  await frame();
  expect(shape("rect").fill.kind).toBe("solid");
});

it("has one field for a font that Japanese and English share, and splits it on request", async () => {
  const root = editor();
  ui!.canvas.text.format({}, {});
  ui!.canvas.select(["a"]);
  ui!.canvas.editor.transact({
    operations: [
      {
        type: "setElementProps",
        elementId: "a",
        props: {
          text: {
            ...shape("a").text!,
            paragraphs: shape("a").text!.paragraphs.map((p) => ({
              ...p,
              inlines: p.inlines.map((i) => ({
                ...i,
                style: { ...i.style, fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "name", value: "Arial" } } },
              })),
            })),
          },
        },
      },
    ],
  });
  ui!.canvas.select(["a"]);
  const panel = root.querySelector<HTMLElement>(".pg-properties")!;
  expect(panel.querySelector('[aria-label="フォント"]')).not.toBeNull();
  expect(panel.querySelector('[aria-label="日本語フォント"]')).toBeNull();
  const split = () => panel.querySelector<HTMLInputElement>('[aria-label="日本語と欧文を分ける"]')!;
  split().click();
  expect(split().checked).toBe(true);
  expect(panel.querySelector('[aria-label="日本語フォント"]')).not.toBeNull();
  split().click();
  expect(panel.querySelector('[aria-label="日本語フォント"]')).toBeNull();
});

it("shows a format that differs in the selection as 混在, in its field and beside the closed title, and sets it for all of them", async () => {
  const root = editor();
  ui!.canvas.select(["a"]);
  ui!.canvas.text.format({ size: 2400 });
  ui!.canvas.select(["a", "b"]);
  const panel = root.querySelector<HTMLElement>(".pg-properties")!;
  const value = (id: string) => panel.querySelector(`[data-section="${id}"] .pg-section-value`)!.textContent;
  expect([...panel.querySelectorAll<HTMLElement>(".pg-section")].map((node) => node.dataset.section)).toEqual([
    "fill",
    "line",
    "text",
    "paragraph",
    "text-box",
    "arrange",
  ]);
  const size = () => panel.querySelector<HTMLInputElement>('[aria-label="文字の大きさ(pt)"]')!;
  expect([size().value, size().placeholder, value("text")]).toEqual(["", "混在", "混在"]);
  await setField(size(), "21");
  for (const id of ["a", "b"]) expect(shape(id).text!.paragraphs[0]!.inlines[0]!.style.size).toBe(2100);
  expect(value("text")).toContain("21 pt");
  // The places differ as well, and one field sets them.
  const y = () => panel.querySelector<HTMLInputElement>('[aria-label="位置Y(cm)"]')!;
  expect([y().value, y().placeholder]).toEqual(["", "混在"]);
  await setField(y(), "1");
  expect(["a", "b"].map((id) => shape(id).frame.y)).toEqual([360000, 360000]);
});

it("marks a toggle whose value differs in the selection, and turns it on for all of them", async () => {
  const root = editor();
  ui!.canvas.select(["a"]);
  ui!.canvas.text.format({ bold: true });
  ui!.canvas.select(["a", "b"]);
  const toggle = (label: string) => root.querySelector<HTMLInputElement>(`.pg-properties [aria-label="${label}"]`)!;
  expect([toggle("太字").getAttribute("aria-pressed"), toggle("斜体").getAttribute("aria-pressed")]).toEqual(["mixed", "false"]);
  expect(toggle("太字").closest("label")!.title).toContain("混在");
  toggle("太字").click();
  await frame();
  for (const id of ["a", "b"]) expect(shape(id).text!.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  expect(toggle("太字").getAttribute("aria-pressed")).toBe("true");
});

it("adds the items that open its panels to the canvas menu, before the host changes the menu", () => {
  const seen: (string | undefined)[][] = [];
  const root = editor({
    contextMenu: (items) => {
      seen.push(items.map((item) => item?.id));
      return items;
    },
  });
  // The keyboard opens the menu for the current selection.
  const open = () => {
    root.querySelector(".pg-stage")!.dispatchEvent(new KeyboardEvent("keydown", { key: "ContextMenu", bubbles: true, cancelable: true }));
    const labels = [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].map((item) => item.firstChild!.textContent!);
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    return labels;
  };
  ui!.canvas.select([]);
  const empty = open();
  const at = empty.indexOf("テキストを挿入");
  expect(empty.slice(at, at + 2)).toEqual(["テキストを挿入", "図形を挿入"]);
  expect(empty.at(-1)).toBe("スライドの設定");
  expect(seen.at(-1)).toContain("insert-shape");
  ui!.canvas.execute([
    { type: "setDeckProps", props: { pageNumbering: { enabled: true, start: 1 } } },
    { type: "setElementProps", elementId: "a", props: { pageNumber: { visible: true } } },
  ]);
  ui!.canvas.select(["a"]);
  const labels = open();
  const settings = labels.indexOf("ページ番号の設定");
  expect(labels.slice(settings, settings + 2)).toEqual(["ページ番号の設定", "通常の文字に変換"]);
  expect(labels.at(-1)).toBe("書式を設定");
});

it("applies the canvas keys to the editor outside the canvas area, except in fields", () => {
  const root = editor();
  ui!.canvas.select(["rect"]);
  const button = root.querySelector<HTMLButtonElement>(".pg-toolbar button")!;
  const press = (target: Element, key: string, init: KeyboardEventInit = {}) =>
    target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
  expect(root.querySelector(".pg-canvas-area")!.contains(button)).toBe(false);
  press(button, "Delete");
  expect(ui!.canvas.editor.deck.slides[0]!.elements.some((el) => el.id === "rect")).toBe(false);
  press(button, "z", { ctrlKey: true });
  expect(ui!.canvas.editor.deck.slides[0]!.elements.some((el) => el.id === "rect")).toBe(true);
  ui!.canvas.select(["rect"]);
  press(root.querySelector('.pg-inspector input[aria-label="位置X(cm)"]')!, "Delete");
  expect(ui!.canvas.editor.deck.slides[0]!.elements.some((el) => el.id === "rect")).toBe(true);
});

it.each([
  ["a check box", '.pg-inspector input[type="checkbox"]', 0],
  ["a list", "select", 0],
  ["a bar", '.pg-color-picker input[type="range"]', 0],
  ["a field for text", '.pg-inspector input[aria-label="位置X(cm)"]', 1000],
])("leaves the keys to %s, and undo to the document where no text is typed", async (_, control, undone) => {
  const root = editor();
  ui!.canvas.select(["rect"]);
  await frame();
  openPopover(root.querySelector<HTMLInputElement>('.pg-inspector input[aria-label="塗りの色"]')!);
  const { canvas } = ui!;
  canvas.execute(setElementFrame(canvas.editor.deck, "rect", { x: 1000 }), "移動");
  await frame();
  const press = (key: string, init: KeyboardEventInit = {}) => {
    root.querySelector(control)!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
    return shape("rect")?.frame.x;
  };
  expect([press("ArrowRight"), press("Delete"), press("a", { ctrlKey: true })]).toEqual([1000, 1000, 1000]);
  expect(canvas.state.selection).toEqual(["rect"]);
  expect(press("z", { ctrlKey: true })).toBe(undone);
  expect(press("z", { ctrlKey: true, shiftKey: true })).toBe(1000);
});

it("keeps the focus in a field whose change draws the edited text again", async () => {
  const root = editor();
  ui!.canvas.select(["a"]);
  ui!.canvas.startEditing("a");
  const spacing = root.querySelector<HTMLInputElement>('.pg-properties [aria-label="行間"]')!;
  spacing.focus();
  spacing.value = "150";
  spacing.dispatchEvent(new Event("input", { bubbles: true }));
  spacing.dispatchEvent(new Event("change", { bubbles: true }));
  expect(shape("a").text!.paragraphs[0]!.lineSpacing).toEqual({ kind: "percent", value: 150000 });
  expect(ui!.canvas.state.mode.kind).toBe("text");
  expect(document.activeElement).toBe(spacing);
  await frame();
});

const tableOf = () => locateElement(ui!.canvas.editor.deck, "table")!.element as TableElement;
const selectCells = (from: number, to: number) =>
  ui!.canvas.selectCells({ tableId: "table", anchor: tableOf().cells[from]!.id, focus: tableOf().cells[to]!.id });

it("adds rows and columns from the bubble, and from the panel where the host shows no bubble", () => {
  const root = editor();
  selectCells(0, 0);
  root.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="行と列"]')!.click();
  expect(root.querySelector(".pg-bubble-popover")!.textContent).toContain("行を上に追加");
  // Three groups with a line between them: the sizes, the rows and the columns. Merging has a button of its own.
  expect(root.querySelectorAll('.pg-bubble-popover [role="separator"], .pg-bubble-popover hr')).toHaveLength(2);
  expect(root.querySelector('.pg-properties [aria-label="行を上に追加"]')).toBeNull();
  // The panel holds no long instructions.
  expect(root.querySelector(".pg-properties")!.textContent).not.toContain("セルをドラッグして");
  ui!.dispose();
  const plain = editor({ selectionBubble: false });
  selectCells(0, 0);
  expect(plain.querySelector('.pg-properties [aria-label="行を上に追加"]')).not.toBeNull();
  expect(plain.querySelectorAll('.pg-properties [aria-label="行の高さを均等に"]')).toHaveLength(1);
});

it("gives a table one of the looks in one step, and marks the look that it has", async () => {
  const root = editor();
  ui!.canvas.select(["table"]);
  const look = (name: string) =>
    [...root.querySelectorAll<HTMLButtonElement>('[role="group"][aria-label="表の見た目"] button')].find(
      (node) => node.textContent === name,
    )!;
  const marked = () => ["白地", "見出し", "縞"].filter((name) => look(name).getAttribute("aria-pressed") === "true");
  const before = tableOf();
  expect(marked()).toEqual([]);
  look("縞").click();
  await frame();
  // Without a third row, both look the same.
  expect(marked()).toEqual(["見出し", "縞"]);
  expect(tableOf().cells[0]).toMatchObject({
    fill: { kind: "solid", color: { kind: "theme", value: "accent1" } },
    borders: { top: { kind: "solid", color: { kind: "theme", value: "lt2" } } },
  });
  ui!.canvas.tables.setCellStyle("table", { fill: { kind: "none" } });
  await frame();
  expect(marked()).toEqual([]);
  ui!.canvas.editor.undo();
  ui!.canvas.editor.undo();
  expect(tableOf()).toEqual(before);
});

it("sets the size of the selected columns, or of all of them, and makes them even", async () => {
  const root = editor();
  const field = () => root.querySelector<HTMLInputElement>('.pg-properties [aria-label="列の幅(cm)"]')!;
  const widths = () => tableOf().columns.map(({ width }) => width);
  ui!.canvas.select(["table"]);
  ui!.showSection("rows-and-columns");
  await frame();
  selectCells(0, 0);
  await setField(field(), "2");
  expect(widths()[0]).toBe(720000);
  expect(widths()[1]).not.toBe(720000);
  ui!.canvas.select(["table"]);
  await frame();
  expect([field().value, field().placeholder]).toEqual(["", "混在"]);
  const even = root.querySelector<HTMLButtonElement>('.pg-properties [aria-label="列の幅を均等に"]')!;
  expect(even.textContent).toBe("均等に");
  even.click();
  await frame();
  expect(widths()[0]).toBe(widths()[1]);
  await setField(field(), "3");
  expect(new Set(widths())).toEqual(new Set([1080000]));
});

it("changes a number by a drag of its name", async () => {
  const root = editor();
  ui!.canvas.select(["rect"]);
  const input = root.querySelector<HTMLInputElement>('[aria-label="位置X(cm)"]')!;
  const name = [...input.closest(".pg-field")!.querySelectorAll<HTMLElement>(".pg-scrub")].find((node) => node.textContent === "X")!;
  name.dispatchEvent(new PointerEvent("pointerdown", { button: 0, clientX: 100, pointerId: 1, bubbles: true }));
  name.dispatchEvent(new PointerEvent("pointermove", { clientX: 120, pointerId: 1, bubbles: true }));
  // The slide follows, and the whole drag is one step of undo. 2px are 0.1 cm.
  await frame();
  expect(shape("rect").frame.x).toBe(360000);
  name.dispatchEvent(new PointerEvent("pointermove", { clientX: 140, pointerId: 1, bubbles: true }));
  name.dispatchEvent(new PointerEvent("pointerup", { clientX: 140, pointerId: 1, bubbles: true }));
  await frame();
  expect(shape("rect").frame.x).toBe(720000);
  ui!.canvas.undo();
  expect(shape("rect").frame.x).toBe(0);
  expect(ui!.canvas.editor.canUndo).toBe(false);
});

it("puts the sections of an extension above those that the editor adds for every element", async () => {
  const { ExtensionRegistry, JsonValue } = await import("@ptica/extension-office/app-api");
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      {
        type: "custom",
        id: "custom",
        name: "独自",
        role: "none",
        description: "",
        frame: createFrame(0, 0, 1000000, 1000000),
        extension: "test.widget",
        dataVersion: 1,
        data: {},
        references: { assets: {}, elements: {} },
      },
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk({
      id: "test.widget",
      model: new ExtensionRegistry({ elements: [{ id: "test.widget", version: 1, schema: JsonValue }] }),
      renderers: new CustomRendererRegistry([
        { id: "test.widget", version: 1, create: () => ({ element: document.createElement("div"), update() {}, dispose() {} }) },
      ]),
      ui: [
        {
          id: "test.widget",
          label: "部品",
          customElement: {
            version: 1,
          },
          sections: () => [
            {
              id: "widget-data",
              title: "データ",
              summary: "3件",
              open: true,
              render: (host) => {
                new PropertyFields(host).textarea("pending", "適用前の入力", "", { rebuildOnChange: false });
              },
            },
            // With the ID of a built-in section, it goes to the top of that one.
            { id: "arrange", title: "", render: (host) => host.append("データの欄") },
          ],
        },
      ],
    }),
  });
  ui.canvas.select(["custom"]);
  const sections = [...root.querySelectorAll<HTMLElement>(".pg-properties .pg-section")];
  expect(sections.map((node) => node.dataset.section)).toEqual(["widget-data", "arrange", "description"]);
  expect(sections[0]!.querySelector(".pg-section-value")!.textContent).toBe("3件");
  expect(sections[1]!.querySelector(".pg-section-body")!.textContent).toMatch(/^データの欄/);
  expect(root.querySelector('.pg-scope-bar [aria-current="page"]')!.textContent).toBe("部品");
  // A field that a button applies keeps what the person typed: leaving it does not draw the panel again.
  const pending = root.querySelector<HTMLTextAreaElement>('[aria-label="適用前の入力"]')!;
  pending.value = "入力中";
  pending.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(root.querySelector('[aria-label="適用前の入力"]')).toBe(pending);
  expect(pending.value).toBe("入力中");
});

it("leaves the focus in the edited text on a press on a button, a choice or a section, and in a field on Enter", () => {
  const root = editor();
  ui!.canvas.select(["a"]);
  ui!.canvas.startEditing("a");
  const mousedown = (node: Element) => {
    const event = new MouseEvent("mousedown", { bubbles: true, cancelable: true });
    node.dispatchEvent(event);
    return event.defaultPrevented;
  };
  const panel = root.querySelector<HTMLElement>(".pg-properties")!;
  expect(mousedown(panel.querySelector('[role="radio"][aria-label="記号"]')!)).toBe(true);
  expect(mousedown(panel.querySelector(".pg-section-head")!)).toBe(true);
  expect(mousedown(panel.querySelector("details > summary")!)).toBe(true);
  // A field needs the focus.
  expect(mousedown(panel.querySelector('[aria-label="文字の大きさ(pt)"]')!)).toBe(false);
  const size = panel.querySelector<HTMLInputElement>('[aria-label="文字の大きさ(pt)"]')!;
  size.focus();
  const enter = new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true });
  size.dispatchEvent(enter);
  expect([enter.defaultPrevented, document.activeElement]).toEqual([true, size]);
  // Without edited text, the focus moves as usual.
  ui!.canvas.exitMode("text");
  ui!.canvas.select(["a"]);
  expect(mousedown(root.querySelector('.pg-properties [role="radio"][aria-label="記号"]')!)).toBe(false);
});

it("goes on editing the text while its paragraphs and its box change", async () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createShape("a", "rect", createFrame(0, 0, 4000000, 2000000), { text: text("本文") })])];
  ui = new StandardEditor(document.body, { deck });
  const field = <T extends HTMLElement>(label: string) => document.querySelector<T>(`.pg-inspector [aria-label="${label}"]`)!;
  ui.canvas.select(["a"]);
  ui.canvas.startEditing("a");
  await frame();
  const shape = () => locateElement(ui!.canvas.editor.deck, "a")!.element as ShapeElement;
  field("記号").click();
  await frame();
  field("段を下げる").click();
  await frame();
  expect(shape().text!.paragraphs[0]!.level).toBe(1);
  await setField(field<HTMLSelectElement>("自動調整"), "resizeShape");
  await setField(field<HTMLSelectElement>("文字の向き"), "eaVert");
  document.querySelector<HTMLElement>('.pg-bubble [aria-label="箇条書き"]')!.click();
  await frame();
  document.querySelector<HTMLElement>('.pg-bubble-popover [aria-label="段を上げる"]')!.click();
  await frame();
  expect(shape().text).toMatchObject({ autofit: { kind: "resizeShape" }, vertical: "eaVert", paragraphs: [{ level: 0 }] });
  expect(ui.canvas.state.mode).toMatchObject({ kind: "text" });
});

it("shows and changes where a child of a turned group is on the slide", async () => {
  const root = editor();
  const { canvas } = ui!;
  const { deck } = canvas.editor;
  const group = createGroup("g", [
    createShape("c1", "rect", createFrame(0, 0, 720000, 360000)),
    createShape("c2", "rect", createFrame(1440000, 0, 720000, 360000)),
    createShape("c3", "rect", createFrame(2880000, 0, 720000, 360000)),
  ]);
  canvas.execute(
    [
      {
        type: "insertElement",
        slideId: deck.slides[0]!.id,
        parentId: null,
        index: 0,
        element: { ...group, frame: { ...group.frame, rot: 5400000 } },
      },
    ],
    "Insert",
  );
  canvas.select(["c1"]);
  const field = (label: string) => root.querySelector<HTMLInputElement>(`.pg-properties [aria-label="${label}"]`)!;
  // The group is 10 by 1 cm and stands upright around its center, so that its first child is at the top.
  expect(["位置X(cm)", "位置Y(cm)", "回転(度)"].map((label) => Number(field(label).value))).toEqual([4, -4, 90]);
  field("位置X(cm)").value = "6";
  field("位置X(cm)").dispatchEvent(new Event("input", { bubbles: true }));
  field("位置X(cm)").dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(["位置X(cm)", "位置Y(cm)", "回転(度)"].map((label) => Number(field(label).value))).toEqual([6, -4, 90]);
  // To the right on the slide is up in the coordinates of the group.
  expect(locateElement(canvas.editor.deck, "c1")!.element.frame).toMatchObject({ x: 0, y: -720000 });
  // The fields of the group tell the frame that a person sees.
  canvas.select(["g"]);
  expect(["位置X(cm)", "横幅(cm)", "高さ(cm)"].map((label) => Number(field(label).value))).toEqual([1, 10, 3]);
});

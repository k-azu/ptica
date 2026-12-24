// @vitest-environment happy-dom
import { locateElement } from "@ptica/core/engine";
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
} from "@ptica/extension-office/model";
import { CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { InspectorIssues, InspectorScopeBar, InspectorTabs, PropertyFields } from "./index.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  ui = undefined;
  document.body.replaceChildren();
});
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
const text = (s: string) => createTextBody([createParagraph([createTextRun(s)])]);

it("タブは閉じた中身をDOMに残して隠し、矢印キーで切り替える", () => {
  const changed = vi.fn();
  const tabs = new InspectorTabs(document, changed);
  document.body.append(tabs.element);
  const panels = tabs.setTabs(
    [
      { id: "style", label: "スタイル" },
      { id: "arrange", label: "配置" },
    ],
    "arrange",
  );
  expect(tabs.active).toBe("arrange");
  expect(panels.style!.hidden).toBe(true);
  expect(panels.arrange!.hidden).toBe(false);
  const [style, arrange] = [...tabs.element.querySelectorAll<HTMLButtonElement>('[role="tab"]')];
  expect(arrange!.getAttribute("aria-selected")).toBe("true");
  arrange!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
  expect(tabs.active).toBe("style");
  expect(changed).toHaveBeenCalledWith("style");
  expect(style!.tabIndex).toBe(0);
  // 1つしかないときはタブの列を出さない。
  tabs.setTabs([{ id: "arrange", label: "配置" }]);
  expect(tabs.element.querySelector<HTMLElement>('[role="tablist"]')!.hidden).toBe(true);
});

it("範囲の階層は現在の範囲を示し、押した範囲を知らせる", () => {
  const selected = vi.fn();
  const bar = new InspectorScopeBar(document, selected);
  bar.update(
    [
      { scope: "document", label: "文書" },
      { scope: "slide", label: "スライド2" },
      { scope: "element", label: "図形" },
    ],
    "element",
  );
  const buttons = [...bar.element.querySelectorAll<HTMLButtonElement>("button")];
  expect(buttons.map((b) => b.textContent)).toEqual(["文書", "スライド2", "図形"]);
  expect(buttons[2]!.getAttribute("aria-current")).toBe("page");
  buttons[0]!.click();
  expect(selected).toHaveBeenCalledWith("document");
});

it("問題の通知の帯は、問題があるときだけ出し、直す操作を呼ぶ", () => {
  const strip = new InspectorIssues(document);
  expect(strip.element.hidden).toBe(true);
  const run = vi.fn();
  strip.update([{ key: "a", severity: "error", message: "はみ出し", actions: [{ label: "直す", run }] }]);
  expect(strip.element.hidden).toBe(false);
  strip.element.querySelector("button")!.click();
  expect(run).toHaveBeenCalled();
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

it("範囲の階層と問題の通知は、ホストが指定した場所に置ける", () => {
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

it("スライドの外に出た要素は、問題の通知から内側へ移動できる", async () => {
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

it("塗りと線は見出しの＋・−で追加・削除し、色なしのときは欄を出さない", async () => {
  const root = editor();
  ui!.canvas.select(["rect"]);
  const panel = root.querySelector<HTMLElement>(".pg-properties")!;
  expect(panel.querySelector('[aria-label="線の色"]')).toBeNull();
  panel.querySelector<HTMLButtonElement>('[aria-label="線を追加"]')!.click();
  await frame();
  expect(shape("rect").line.kind).toBe("solid");
  expect(panel.querySelector('[aria-label="線の色"]')).not.toBeNull();
  panel.querySelector<HTMLButtonElement>('[aria-label="塗りを削除"]')!.click();
  await frame();
  expect(shape("rect").fill).toEqual({ kind: "none" });
  expect(panel.querySelector('[aria-label="塗りの色"]')).toBeNull();
  expect(panel.querySelector('[aria-label="塗りを追加"]')).not.toBeNull();
});

it("日本語と欧文が同じフォントなら1つの欄にまとめ、分けることもできる", async () => {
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
  [...panel.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.textContent === "日本語と欧文を分ける")!.click();
  expect(panel.querySelector('[aria-label="日本語フォント"]')).not.toBeNull();
  // 行間は値と単位を1つの欄に並べる。
  const spacing = panel.querySelector('[aria-label="行間"]')!.closest("label")!;
  expect(spacing.querySelector('[aria-label="行間の単位"]')).not.toBeNull();
});

it("複数選択では共通の書式をタブで出し、揃っていない値は「混在」と示して全体に適用する", async () => {
  const root = editor();
  ui!.canvas.select(["a"]);
  ui!.canvas.text.format({ size: 2400 });
  ui!.canvas.select(["a", "b"]);
  const panel = root.querySelector<HTMLElement>(".pg-properties")!;
  expect([...panel.querySelectorAll('[role="tab"]')].map((t) => t.textContent)).toEqual(["スタイル", "テキスト", "配置"]);
  const size = panel.querySelector<HTMLInputElement>('[aria-label="文字の大きさ(pt)"]')!;
  expect(size.value).toBe("");
  expect(size.placeholder).toBe("混在");
  size.value = "21";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  size.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  for (const id of ["a", "b"]) expect(shape(id).text!.paragraphs[0]!.inlines[0]!.style.size).toBe(2100);
  panel.querySelector<HTMLButtonElement>('[aria-label="グループ化"]')!.click();
  await frame();
  expect(ui!.canvas.editor.deck.slides[0]!.elements.some((el) => el.type === "group")).toBe(true);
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
    const labels = [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].map((item) => item.textContent ?? "");
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    return labels;
  };
  ui!.canvas.select([]);
  const empty = open();
  const at = empty.indexOf("テキストを挿入");
  expect(empty.slice(at, at + 2)).toEqual(["テキストを挿入", "図形を挿入"]);
  expect(empty.at(-1)).toBe("スライドの設定（レイアウト・背景・配色・ページ番号）");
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
  // Drawing the edited text again focuses it. The field that made the change keeps the focus.
  expect(ui!.canvas.state.mode.kind).toBe("text");
  expect(document.activeElement).toBe(spacing);
  await frame();
});

it("has the rows and columns of a table in the bubble, and in the panel where the host shows no bubble", () => {
  const root = editor();
  ui!.canvas.select(["table"]);
  root.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="行と列"]')!.click();
  expect(root.querySelector(".pg-bubble-popover")!.textContent).toContain("内容に合わせて行高を調整");
  expect(root.querySelector('.pg-properties [aria-label="内容に合わせて行高を調整"]')).toBeNull();
  // The panel holds no long instructions.
  expect(root.querySelector(".pg-properties")!.textContent).not.toContain("セルをドラッグして");
  ui!.dispose();
  const plain = editor({ selectionBubble: false });
  ui!.canvas.select(["table"]);
  expect(plain.querySelector('.pg-properties [aria-label="内容に合わせて行高を調整"]')).not.toBeNull();
});

it("位置の記号を左右にドラッグして数値を変える", async () => {
  const root = editor();
  ui!.canvas.select(["rect"]);
  const input = root.querySelector<HTMLInputElement>('[aria-label="位置X(cm)"]')!;
  const prefix = input.closest("label")!.querySelector<HTMLElement>(".pg-field-prefix")!;
  expect(prefix.classList.contains("pg-scrub")).toBe(true);
  prefix.dispatchEvent(new PointerEvent("pointerdown", { button: 0, clientX: 100, pointerId: 1, bubbles: true }));
  prefix.dispatchEvent(new PointerEvent("pointermove", { clientX: 120, pointerId: 1, bubbles: true }));
  prefix.dispatchEvent(new PointerEvent("pointerup", { clientX: 120, pointerId: 1, bubbles: true }));
  await frame();
  // 2pxで0.1cm。20px右へ動かすと1cm増える。
  expect(shape("rect").frame.x).toBe(360000);
});

it("UI拡張が宣言したタブに設定欄を出し、配置のタブを共通で加える", async () => {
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
  const received: string[] = [];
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
            tabs: [
              { id: "main", label: "部品" },
              { id: "data", label: "データ" },
            ],
            properties(host, _element, _ui, tabs) {
              received.push(...Object.keys(tabs));
              expect(host).toBe(tabs.main);
              tabs.data!.append(document.createTextNode("データの欄"));
              new PropertyFields(tabs.data!).textarea("pending", "適用前の入力", "", { rebuildOnChange: false });
            },
          },
        },
      ],
    }),
  });
  ui.canvas.select(["custom"]);
  expect([...root.querySelectorAll('[role="tab"].pg-inspector-tab')].map((t) => t.textContent)).toEqual(["部品", "データ", "配置"]);
  expect(received).toEqual(["main", "data"]);
  expect(root.querySelector('[data-inspector-tab="data"]')!.textContent).toContain("データの欄");
  expect(root.querySelector('.pg-scope-bar [aria-current="page"]')!.textContent).toBe("部品");
  // 別の適用ボタンで反映する欄は、確定（change）しても描き直さず、入力を保つ。
  const pending = root.querySelector<HTMLTextAreaElement>('[aria-label="適用前の入力"]')!;
  pending.value = "入力中";
  pending.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(root.querySelector('[aria-label="適用前の入力"]')).toBe(pending);
  expect(pending.value).toBe("入力中");
});

it("文字の編集中は、ボタン・ラジオ・タブを押してもフォーカスを移さず、数値欄の確定のEnterを文字に送らない", () => {
  const root = editor();
  ui!.canvas.select(["a"]);
  ui!.canvas.startEditing("a");
  const mousedown = (node: Element) => {
    const event = new MouseEvent("mousedown", { bubbles: true, cancelable: true });
    node.dispatchEvent(event);
    return event.defaultPrevented;
  };
  const panel = root.querySelector<HTMLElement>(".pg-properties")!;
  expect(mousedown(panel.querySelector('[role="radio"][aria-label="記号の箇条書き"]')!)).toBe(true);
  expect(mousedown(panel.querySelector('[role="tab"]')!)).toBe(true);
  expect(mousedown(panel.querySelector("details > summary")!)).toBe(true);
  // 入力欄・選択欄はフォーカスが要るので止めない。
  expect(mousedown(panel.querySelector('[aria-label="文字の大きさ(pt)"]')!)).toBe(false);
  expect(mousedown(panel.querySelector("select")!)).toBe(false);
  const size = panel.querySelector<HTMLInputElement>('[aria-label="文字の大きさ(pt)"]')!;
  const enter = new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true });
  size.dispatchEvent(enter);
  expect(enter.defaultPrevented).toBe(true);
  // 編集していないときは、通常どおりフォーカスを移す。
  ui!.canvas.exitMode("text");
  ui!.canvas.select(["a"]);
  expect(mousedown(root.querySelector('.pg-properties [role="radio"][aria-label="記号の箇条書き"]')!)).toBe(false);
});

it("shows and changes where a child of a turned group is on the slide, and joins children in their group", async () => {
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
  canvas.select(["c1", "c2"]);
  field("グループ化").click();
  await frame();
  const [joined] = canvas.state.selection;
  expect(locateElement(canvas.editor.deck, joined!)).toMatchObject({ parentId: "g", element: { type: "group" } });
});

// @vitest-environment happy-dom
import {
  addSlide,
  applyMasterLayout,
  createDeck,
  Editor,
  masterPlaceholder,
  setPlainText,
  upsertMasterLayout,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

// Building the editor with the pictures of the layouts takes most of the time.
vi.setConfig({ testTimeout: 20_000 });

let ui: StandardEditor, root: HTMLElement;
const [TEXT, COMPARE, , SECTION, , BLANK] = [1, 2, 3, 4, 5, 6].map((n) => `standard.layout${n}`) as [
  string,
  string,
  string,
  string,
  string,
  string,
];
beforeEach(() => {
  const editor = new Editor(createDeck());
  for (const [i, layout] of [TEXT, COMPARE, TEXT].entries()) editor.transact({ operations: addSlide(editor.deck, `s${i + 1}`, i, layout) });
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: editor.deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const deck = () => ui.canvas.editor.deck;
const layouts = () => deck().slides.map((slide) => slide.masterLayoutId);
const button = (name: string) => root.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`)!;
const popover = () => root.querySelector<HTMLElement>(".pg-layout-popover");
const cell = (layout: string) => popover()!.querySelector<HTMLButtonElement>(`[data-layout-id="${layout}"]`)!;
const thumb = (id: string) => root.querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
const item = (name: string) =>
  [...root.querySelectorAll<HTMLButtonElement>("[role=menuitem]")].find((it) => it.firstChild!.textContent === name)!;
const select = (...ids: string[]) => ui.canvas.selectSlides(ids);

it("adds a slide with the chosen layout after the shown one, and marks the layout of that one", () => {
  ui.canvas.selectSlide(1);
  button("レイアウトから追加").click();
  expect(popover()!.getAttribute("aria-label")).toBe("レイアウトから追加");
  expect(cell(COMPARE).getAttribute("aria-checked")).toBe("true");
  expect(cell(COMPARE).textContent).toContain("今のレイアウト");
  expect(popover()!.querySelectorAll('[aria-checked="true"]')).toHaveLength(1);
  expect(document.activeElement).toBe(cell(COMPARE));
  cell(BLANK).click();
  expect(popover()).toBeNull();
  expect(layouts()).toEqual([TEXT, COMPARE, BLANK, TEXT]);
  expect(ui.canvas.state.slideIndex).toBe(2);
  ui.canvas.undo();
  expect(layouts()).toEqual([TEXT, COMPARE, TEXT]);
});

it("gives all selected slides the layout in one step, and leaves alone those that have it", () => {
  const title = deck().slides[1]!.elements[0]!.id;
  ui.canvas.execute([
    ...setPlainText(deck(), { elementId: title }, "売上"),
    { type: "setElementProps", elementId: title, props: { frame: { ...deck().slides[1]!.elements[0]!.frame, x: 5 } } },
  ]);
  const before = deck();
  select("s1", "s2");
  button("レイアウトを変更").click();
  expect(popover()!.getAttribute("aria-label")).toBe("2枚のレイアウトを変更");
  // The two have different layouts, so none is the current one.
  expect(popover()!.querySelector('[aria-checked="true"]')).toBeNull();
  cell(COMPARE).click();
  expect(layouts()).toEqual([COMPARE, COMPARE, TEXT]);
  expect(deck().slides[1]).toEqual(before.slides[1]);
  ui.canvas.undo();
  expect(deck()).toEqual(before);
});

it("opens from the menu of a slide in the list, and gives the focus back to the list", () => {
  thumb("s3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  item("レイアウト").click();
  item("絵で選ぶ…").click();
  cell(SECTION).click();
  expect(layouts()).toEqual([TEXT, COMPARE, SECTION]);
  expect(document.activeElement).toBe(thumb("s3"));
});

it("closes on Escape and on a second press of its button, and goes back to the button", () => {
  const add = button("レイアウトから追加");
  add.click();
  expect(add.getAttribute("aria-expanded")).toBe("true");
  popover()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  expect(popover()).toBeNull();
  expect(document.activeElement).toBe(add);
  add.click();
  add.click();
  expect(popover()).toBeNull();
  expect(deck().slides).toHaveLength(3);
});

it("follows what others do to the layouts while it is open, and closes when they delete the slide", () => {
  ui.canvas.selectSlide(0);
  button("レイアウトを変更").click();
  const master = deck().masters![0]!;
  const others = (operations: Parameters<typeof ui.canvas.editor.transact>[0]["operations"]) =>
    expect(ui.canvas.editor.transact({ operations, origin: "external" }).ok).toBe(true);
  others(
    upsertMasterLayout(deck(), {
      id: "by-others",
      name: "追加分",
      masterId: master.id,
      background: master.background,
      elements: [masterPlaceholder("by-others-title", "title")],
    }),
  );
  expect(cell("by-others").textContent).toContain("追加分");
  others(applyMasterLayout(deck(), "s1", "by-others"));
  expect(cell("by-others").getAttribute("aria-checked")).toBe("true");
  cell(BLANK).click();
  expect(layouts()[0]).toBe(BLANK);
  button("レイアウトを変更").click();
  others([{ type: "deleteSlide", slideId: "s1" }]);
  expect(popover()).toBeNull();
});

it("says why nothing changes while the document cannot be edited", () => {
  button("レイアウトから追加").click();
  ui.canvas.lockEditing(true);
  cell(BLANK).click();
  expect(deck().slides).toHaveLength(3);
  expect(ui.notice?.text).toContain("「スライドの追加」ができませんでした");
});

it("closes when another document opens", () => {
  button("レイアウトから追加").click();
  ui.replaceDocument(createDeck(), {});
  expect(popover()).toBeNull();
});

// @vitest-environment happy-dom
// The changes of an agent while the person edits a layout: the AI tab and its marks beside the masters, and a comparison
// that covers the layout and gives it back.

import { locateElement, placeholderPrompt, setPlaceholderPrompt, setPlainText } from "@ptica/core/app-api";
import { addSlide, createDeck, Editor, type ShapeElement } from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { type EditedByAi, editedByAi } from "../../../../tests/fixtures/edited-by-ai.ts";

// Every test draws the pictures of masters and layouts in happy-dom, which takes seconds under concurrent load.
vi.setConfig({ testTimeout: 20_000 });

let root: HTMLElement;
let app: EditedByAi;
let layout: string;
let title: string;
beforeEach(() => {
  const editor = new Editor(createDeck());
  for (const id of ["s1", "s2", "s3"]) editor.transact({ operations: addSlide(editor.deck, id) });
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, editor.deck);
  layout = deck().slides[0]!.masterLayoutId!;
  title = shownLayout().elements.find(({ placeholder }) => placeholder?.kind === "title")!.id;
});
afterEach(() => {
  app.ui.dispose();
  document.body.replaceChildren();
});

const deck = () => app.ui.canvas.editor.deck;
const shownLayout = () => deck().masterLayouts!.find(({ id }) => id === layout)!;
const tab = (label: string) => [...root.querySelectorAll<HTMLButtonElement>(".pg-tab")].find((node) => node.textContent === label)!;
/** The tab that shows, by its button and by its panel. */
const openTab = () => {
  const chosen = root.querySelector<HTMLElement>('.pg-tab[aria-selected="true"]')!;
  const panels = [...root.querySelectorAll<HTMLElement>(".pg-tab-panel:not([hidden])")].map(({ id }) => id);
  expect(panels).toEqual([chosen.getAttribute("aria-controls")]);
  return chosen.textContent;
};
const press = (label: string, parent: ParentNode = root) =>
  [...parent.querySelectorAll("button")].find((button) => button.textContent === label)!.click();
const back = () => press("編集に戻る");
const bar = () => root.querySelector(".pg-way-back-what")!.textContent;
const editLayout = () => press("レイアウトを編集");
const shown = () => ({
  comparing: root.dataset.comparing !== undefined,
  slide: app.ui.canvas.state.slideId,
  list: [".pg-slides", ".pg-designs"].filter((list) => !root.querySelector<HTMLElement>(list)!.hidden),
});
const notes = (slideId: string) => ({ type: "setSpeakerNotes", slideId, text: "ノート" });
const repaint = (value: string) => ({
  type: "upsertMasterLayout",
  layout: { ...shownLayout(), background: { kind: "solid", color: { kind: "rgb", value } } },
});
async function confirm(parent: ParentNode): Promise<void> {
  press("確認する", parent);
  await app.settle();
}

it.each([
  ["its notice, over the settings", "デザイン", () => root.querySelector(".pg-notice")!],
  ["its card, in the AI tab", "AI", () => root.querySelector(".pg-change-card")!],
] as const)(
  "covers a layout with a change opened from %s, and gives back the layout, its tab and that of the slides",
  async (_, own, from) => {
    tab("ノート").click();
    editLayout();
    expect(openTab()).toBe("デザイン");
    await app.write([notes("s2")]);
    tab(own).click();
    await confirm(from());
    expect(shown()).toEqual({ comparing: true, slide: layout, list: [".pg-slides"] });
    expect(openTab()).toBe("AI");
    back();
    expect(shown()).toEqual({ comparing: false, slide: layout, list: [".pg-designs"] });
    expect([openTab(), bar()]).toEqual([own, `マスター編集${shownLayout().name}`]);
    back();
    expect([shown(), openTab()]).toEqual([{ comparing: false, slide: "s1", list: [".pg-slides"] }, "ノート"]);
    editLayout();
    expect(openTab()).toBe("デザイン");
  },
);

it("says on the AI tab that a change of the layout waits, also while the layout itself shows, until the person looks at it", async () => {
  editLayout();
  const before = deck();
  await app.write([repaint("FF0000")]);
  const marks = () => [tab("AI").hasAttribute("data-unseen"), tab("AI").title];
  expect(marks()).toEqual([true, "まだ見ていない変更があります"]);
  tab("AI").click();
  await confirm(root.querySelector(".pg-change-card")!);
  back();
  tab("デザイン").click();
  expect(marks()).toEqual([false, ""]);
  app.ui.canvas.undo();
  expect(deck()).toEqual(before);
  expect(shown()).toEqual({ comparing: false, slide: layout, list: [".pg-designs"] });
});

it.each([
  ["thumbnail", ".pg-thumb"],
  ["marker", ".pg-slide-marker"],
])("leads from the %s of an unchanged slide out of the masters, to editing on that slide", async (_, item) => {
  editLayout();
  await app.write([notes("s2")]);
  await confirm(root.querySelector(".pg-notice")!);
  [...root.querySelectorAll<HTMLButtonElement>(item)].find(({ dataset }) => dataset.slideId === "s3")!.click();
  expect(shown()).toEqual({ comparing: false, slide: "s3", list: [".pg-slides"] });
  expect([openTab(), root.querySelector<HTMLElement>(".pg-way-back")!.hidden]).toEqual(["デザイン", true]);
  expect(root.querySelector<HTMLElement>(".pg-design-effect")!.hidden).toBe(true);
});

it("goes with Escape from the large view to the cards, the layout, nothing selected and the slide", async () => {
  editLayout();
  app.ui.canvas.select([title]);
  await app.write([notes("s2")]);
  await confirm(root.querySelector(".pg-notice")!);
  root.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();
  const step = () => {
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    const mode = root.querySelector<HTMLElement>(".pg-compare-pane")?.dataset.mode ?? "cards";
    return [shown().comparing ? mode : "editing", app.ui.canvas.state.slideId, app.ui.canvas.state.selection];
  };
  expect([step(), step(), step(), step()]).toEqual([
    ["cards", layout, [title]],
    ["editing", layout, [title]],
    ["editing", layout, []],
    ["editing", "s1", []],
  ]);
});

it("shows a change of the open layout at once beside the work of the person, and undoes each on its own", async () => {
  editLayout();
  const { canvas } = app.ui;
  const before = deck();
  expect(canvas.execute(setPlaceholderPrompt(deck(), title, "結論を書く"), "案内の文の変更")).toBe(true);
  canvas.select([title]);
  const mine = deck();
  await app.write([repaint("FF0000")], { title: "背景を赤くする" });
  expect(root.querySelector(".pg-notice")!.textContent).toContain("背景を赤くする");
  expect(shownLayout().background).toMatchObject({ color: { value: "FF0000" } });
  expect(placeholderPrompt(locateElement(deck(), title)!.element as ShapeElement)).toBe("結論を書く");
  expect(canvas.state).toMatchObject({ slideId: layout, selection: [title] });
  canvas.undo();
  expect(deck()).toEqual(mine);
  canvas.undo();
  expect(deck()).toEqual(before);
  expect(canvas.state.slideId).toBe(layout);
});

it("shows the master when an agent deletes the open layout, says so, and gives the layout back with the undo", async () => {
  const unused = deck().masterLayouts!.find(({ id }) => deck().slides.every(({ masterLayoutId }) => masterLayoutId !== id))!;
  app.ui.canvas.openDesign(unused.id);
  await app.write([{ type: "deleteMasterLayout", layoutId: unused.id }], { title: "使わないレイアウトを消す" });
  expect(shown()).toEqual({ comparing: false, slide: unused.masterId, list: [".pg-designs"] });
  expect(root.querySelector(".pg-notice")!.textContent).toContain("使わないレイアウトを消す");
  await confirm(root.querySelector(".pg-notice")!);
  expect(root.querySelector(".pg-compare-pane")!.textContent).toContain("マスターとレイアウト");
  back();
  expect([shown().slide, bar()]).toEqual([unused.masterId, `マスター編集${deck().masters![0]!.name}`]);
  app.ui.canvas.undo();
  expect(deck().masterLayouts).toContainEqual(unused);
});

it("compares a changed prompt on a slide that shows it, and calls the slides unchanged where a person wrote over it", async () => {
  const { canvas } = app.ui;
  for (const slide of [0, 2]) {
    const own = deck().slides[slide]!.elements.find(({ placeholder }) => placeholder?.sourceId === title)!;
    expect(canvas.execute(setPlainText(deck(), { elementId: own.id }, "書いた見出し"), "見出し")).toBe(true);
  }
  editLayout();
  await app.write([{ type: "updateDesignContent", designId: layout, elementId: title, text: "結論を書く" }]);
  await confirm(root.querySelector(".pg-notice")!);
  const sides = [...root.querySelectorAll<HTMLElement>(".pg-compare-card .cx-slide")].map((slide) => [
    slide.dataset.slideId,
    slide.querySelector(".cx-placeholder-prompt")!.textContent.replaceAll("\u200b", ""),
  ]);
  expect(sides).toEqual([
    ["s2", "タイトルを入力"],
    ["s2", "結論を書く"],
  ]);
  expect([...root.querySelectorAll(".pg-thumb")].map((thumb) => thumb.hasAttribute("data-unchanged"))).toEqual([true, false, true]);
});

it("leaves the layout alone when the offer to search the slides is taken during a comparison", async () => {
  editLayout();
  await app.write([notes("s2")]);
  tab("AI").click();
  app.ui.canvas.find.open();
  await confirm(root.querySelector(".pg-change-card")!);
  press("編集に戻って検索", root.querySelector(".pg-notice")!);
  expect([shown(), app.ui.canvas.find.panel.hidden]).toEqual([{ comparing: true, slide: layout, list: [".pg-slides"] }, true]);
  back();
  expect(shown()).toEqual({ comparing: false, slide: layout, list: [".pg-designs"] });
});

// @vitest-environment happy-dom

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type TextBody,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { reviewOf } from "../../../../tests/fixtures/review-of.ts";
import { StandardEditor } from "../standard-editor.ts";
import type { ReviewAccept, ReviewHandlers, ReviewInput, ReviewReject } from "./review-input.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

function slide(id: string, text: string) {
  return createSlide(id, [
    createTextBox(`${id}-text`, createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun(text)])])),
  ]);
}

/** 10:42 on the clock of whoever runs the test, so that what the review shows does not depend on when it runs. */
const ARRIVED = new Date(2026, 0, 2, 10, 42).getTime();

function setup(change: (deck: ReturnType<typeof createEmptyDeck>) => void = () => {}) {
  const deck = createEmptyDeck();
  deck.slides = [slide("s1", "一枚目"), slide("s2", "二枚目")];
  change(deck);
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return { root };
}

const proposed = (change: Omit<Parameters<typeof reviewOf>[1], "at">) => reviewOf(ui.canvas.editor, { ...change, at: ARRIVED });

function handlers() {
  const accepted: ReviewAccept[] = [];
  const rejected: ReviewReject[] = [];
  const later = vi.fn();
  const review: ReviewHandlers = {
    accept: (request) => {
      accepted.push(request);
      return { ok: true };
    },
    reject: (request) => {
      rejected.push(request);
      return { ok: true };
    },
    later,
  };
  return { review, accepted, rejected, later };
}

const notes = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const button = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>(".pg-review-panel button")].find((b) => b.textContent === label);
const primary = () => document.querySelector<HTMLButtonElement>(".pg-review-accept")!;
const cards = () => [...document.querySelectorAll<HTMLElement>(".pg-review-card")].map((card) => card.dataset.unit);
const checkboxes = () => [...document.querySelectorAll<HTMLInputElement>('.pg-review-panel .pg-review-unit input[type="checkbox"]')];
const pane = () => document.querySelector<HTMLElement>(".pg-review-pane")!;
const head = () => document.querySelector<HTMLElement>(".pg-review-head")!;
const panelButtons = () => [...document.querySelectorAll<HTMLButtonElement>(".pg-review-panel button")].map((b) => b.textContent);
/** A key pressed while the focus is in the review, as a person presses it. */
const press = (key: string, init: KeyboardEventInit = {}) =>
  pane().dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, ...init }));
const tab = (label: string) => [...document.querySelectorAll<HTMLButtonElement>(".pg-tab")].find((t) => t.textContent === label)!;

function open(input: ReviewInput): ReturnType<typeof handlers> {
  const parts = handlers();
  ui.openReview(input, parts.review);
  return parts;
}

it("locks the editor while the user reviews and gives it back when the review closes", () => {
  const { root } = setup();
  tab("ノート").click();
  const input = proposed({ label: "ノートを書く", edits: [notes("s1", "はじめに")] });
  const parts = open(input);
  expect(root.dataset.review).toBe(input.id);
  expect(ui.reviewId).toBe(input.id);
  expect(tab("AI").getAttribute("aria-selected")).toBe("true");
  expect(tab("デザイン").disabled).toBe(true);
  expect(tab("ノート").disabled).toBe(true);
  expect(root.querySelector<HTMLButtonElement>('button[aria-label="元に戻す"]')!.disabled).toBe(true);
  // An editing shortcut does not reach the canvas while the review is open.
  const undo = vi.spyOn(ui.canvas, "undo");
  press("z", { ctrlKey: true });
  expect(undo).not.toHaveBeenCalled();
  ui.closeReview();
  expect(ui.reviewId).toBeUndefined();
  expect(root.dataset.review).toBeUndefined();
  expect(tab("デザイン").disabled).toBe(false);
  expect(tab("ノート").getAttribute("aria-selected")).toBe("true");
  expect(parts.later).not.toHaveBeenCalled();
});

it("keeps the slide list and the menus from changing the document while the user reviews (U3)", () => {
  const { root } = setup();
  ui.canvas.execute([notes("s2", "the person's own note")] as never, "ノート");
  ui.canvas.select(["s1-text"]);
  ui.canvas.clipboard.copySelection();
  ui.canvas.copyFormat();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  open(input);
  const before = ui.canvas.editor.deck;
  const menuButton = (label: string) =>
    [...root.querySelectorAll<HTMLButtonElement>("button")].find((b) => (b.getAttribute("aria-label") ?? b.textContent) === label)!;
  for (const label of ["スライドを追加", "スライドを複製", "スライドを削除", "要素を複製", "要素を貼り付け", "書式を貼り付け"]) {
    expect(menuButton(label), label).toBeTruthy();
    menuButton(label).click();
  }
  root.querySelector(".pg-thumb")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(root.querySelector(".pg-context-menu:not([hidden])")).toBeNull();
  expect(ui.canvas.editor.deck).toBe(before);
  expect(root.querySelector<HTMLElement>(".pg-slide-actions")!.inert).toBe(true);
  // The document menu's commands that change the document say they wait.
  expect(["別の資料からスライドを追加", "マスター編集"].map((label) => menuButton(label).disabled)).toEqual([true, true]);
  // The notice that follows an accept still undoes it while the next review is open, through the same step as Ctrl+Z.
  ui.canvas.undo();
  expect(ui.canvas.editor.deck.slides[1]!.notes).toBe("");
  ui.closeReview();
  expect(root.querySelector<HTMLElement>(".pg-slide-actions")!.inert).toBe(false);
  expect(menuButton("マスター編集").disabled).toBe(false);
  menuButton("スライドを追加").click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(3);
});

it("keeps an image bullet whose file the person chose before a review opened from changing the document under it (U3)", async () => {
  const { root } = setup();
  ui.canvas.select(["s1-text"]);
  let chooser: HTMLInputElement | undefined;
  vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(function (this: HTMLInputElement) {
    chooser = this;
  });
  vi.spyOn(HTMLImageElement.prototype, "decode").mockResolvedValue(undefined);
  vi.spyOn(HTMLImageElement.prototype, "naturalWidth", "get").mockReturnValue(4);
  vi.spyOn(HTMLImageElement.prototype, "naturalHeight", "get").mockReturnValue(4);
  [...root.querySelectorAll<HTMLButtonElement>(".pg-properties button")].find((b) => b.textContent === "画像を箇条書きに使う…")!.click();
  expect(chooser?.type).toBe("file");
  open(proposed({ label: "ノート", edits: [notes("s1", "一つ目")] }));
  const before = ui.canvas.editor.deck;
  Object.defineProperty(chooser, "files", { value: [new File([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], "bullet.png")] });
  chooser!.onchange!(new Event("change"));
  await new Promise((resolve) => setTimeout(resolve, 20));
  expect(ui.canvas.editor.deck).toBe(before);
  expect(root.querySelector(".pg-status[data-error]")?.textContent).toBe("編集中の変換や提案の確認を終えてください");
  // Once the review closes, the same choice applies.
  ui.closeReview();
  ui.canvas.select(["s1-text"]);
  [...root.querySelectorAll<HTMLButtonElement>(".pg-properties button")].find((b) => b.textContent === "画像を箇条書きに使う…")!.click();
  Object.defineProperty(chooser, "files", { value: [new File([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], "bullet.png")] });
  chooser!.onchange!(new Event("change"));
  await vi.waitFor(() =>
    expect((ui.canvas.editor.deck.slides[0]!.elements[0] as { text: TextBody }).text.paragraphs[0]!.bullet.kind).toBe("image"),
  );
  vi.restoreAllMocks();
});

it("gives the inspector back as it was before the review, closed or open, wide or narrow", () => {
  const { root } = setup();
  const toggle = root.querySelector<HTMLButtonElement>('[data-panel-toggle="inspectorCollapsed"]')!;
  const tooltip = toggle.title;
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const rect = { width: 1200, height: 800, top: 0, left: 0, right: 1200, bottom: 800, x: 0, y: 0, toJSON: () => ({}) };
  const size = vi.spyOn(root, "getBoundingClientRect").mockReturnValue(rect as DOMRect);
  // Wide, with the panel closed: the review opens it for its controls and closes it again.
  toggle.click();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  open(input);
  expect(root.dataset.inspectorCollapsed).toBe("false");
  expect(toggle.title).not.toBe(tooltip);
  ui.closeReview();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  expect(toggle.title).toBe(tooltip);
  // Narrow, where the panel would cover the slide: closing the review leaves it closed.
  size.mockReturnValue({ ...rect, width: 480, right: 480 } as DOMRect);
  open(input);
  expect(root.dataset.inspectorCollapsed).toBe("true");
  ui.closeReview();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  expect(tab("デザイン").getAttribute("aria-selected")).toBe("true");
  // Open while wide, narrow by the time the review ends, as when the next review opens in a narrowed window: the panel
  // would now cover the slide, so it stays closed.
  size.mockReturnValue(rect as DOMRect);
  toggle.click();
  open(input);
  expect(root.dataset.inspectorCollapsed).toBe("false");
  size.mockReturnValue({ ...rect, width: 480, right: 480 } as DOMRect);
  open(proposed({ label: "二つ目", edits: [notes("s2", "二つ目")] }));
  expect(root.dataset.inspectorCollapsed).toBe("true");
  ui.closeReview();
  expect(root.dataset.inspectorCollapsed).toBe("true");
});

it("applies only the units the user kept, with their comment", () => {
  setup();
  const input = proposed({ label: "両方", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const parts = open(input);
  expect(cards()).toEqual(["slide:s1", "slide:s2"]);
  expect(primary().textContent).toBe("すべて反映");
  const second = checkboxes()[1]!;
  second.checked = false;
  second.dispatchEvent(new Event("change"));
  expect(primary().textContent).toBe("選んだ 1 件を反映");
  document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "二枚目は今のままで";
  primary().click();
  expect(parts.accepted).toEqual([{ id: input.id, version: ui.canvas.editor.version, units: ["slide:s1"], comment: "二枚目は今のままで" }]);
});

it("refuses to apply nothing and says what to do", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(input);
  const box = checkboxes()[0]!;
  box.checked = false;
  box.dispatchEvent(new Event("change"));
  expect(primary().disabled).toBe(true);
  expect(document.querySelector(".pg-review-hint")?.textContent).toContain("選んでください");
  primary().click();
  expect(parts.accepted).toEqual([]);
});

it("sends the proposal back with the comment", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(input);
  document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "別の案で";
  button("差し戻す")!.click();
  expect(parts.rejected).toEqual([{ ids: [input.id], comment: "別の案で" }]);
});

it("shows a warning when the accept was refused because a revision arrived first", async () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = handlers();
  ui.openReview(input, { ...parts.review, accept: () => ({ ok: false, revised: true }) });
  primary().click();
  await vi.waitFor(() => expect(document.querySelector(".pg-review-warn")?.textContent).toContain("改訂"));
  expect(primary().disabled).toBe(false);
});

it("says that it did not apply when the document changed after the review was drawn", async () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = handlers();
  ui.openReview(input, { ...parts.review, accept: () => ({ ok: false, changed: true }) });
  primary().click();
  await vi.waitFor(() =>
    expect(document.querySelector(".pg-review-warn")?.textContent).toBe(
      "反映しませんでした。押したときに文書が変わっていたためです。今の内容を確かめてから、もう一度反映してください。",
    ),
  );
  expect(primary().disabled).toBe(false);
});

it("outlines the changes until the switch or the H key turns them off", () => {
  setup();
  const input = proposed({
    label: "文字を変える",
    edits: [{ type: "setPlainText", elementId: "s1-text", text: "書き直し" }],
  });
  open(input);
  const view = pane();
  expect(view.dataset.outlines).toBe("shown");
  expect(view.querySelectorAll(".pg-review-changed").length).toBeGreaterThan(0);
  document.querySelector<HTMLButtonElement>(".pg-review-switch")!.click();
  expect(view.dataset.outlines).toBe("hidden");
  press("h");
  expect(view.dataset.outlines).toBe("shown");
});

it("marks an added element with its own outline", () => {
  setup();
  const input = proposed({
    label: "図形を足す",
    edits: [{ type: "addShape", slideId: "s1", id: "added", geometry: "rect", rect: { x: 10, y: 10, width: 50, height: 20 } }],
  });
  open(input);
  expect(document.querySelectorAll(".pg-review-added").length).toBe(1);
});

it("lists and outlines a change of the stacking order, also when it is the whole proposal", () => {
  setup((deck) =>
    deck.slides[0]!.elements.push(
      createTextBox("s1-box", createFrame(0, 700000, 3000000, 600000), createTextBody([createParagraph([createTextRun("箱")])])),
    ),
  );
  const input = proposed({ label: "前に出す", edits: [{ type: "reorderElements", elementIds: ["s1-text"], order: "front" }] });
  open(input);
  const rows = [...document.querySelectorAll(".pg-review-card .pg-review-row-change")].map((row) => row.textContent);
  expect(rows).toEqual(["テキストの重なり順最背面→最前面"]);
  expect(document.querySelector(".pg-review-card .pg-review-count")?.textContent).toBe("変更 1件");
  const outlined = [...pane().querySelectorAll(".pg-review-changed")].map((node) => node.getAttribute("data-element-id"));
  expect(outlined).toContain("s1-text");
});

it("lists each value a format change sets, with its value before and after", () => {
  setup();
  const input = proposed({
    label: "目立たせる",
    edits: [{ type: "setTextStyle", target: { elementId: "s1-text" }, style: { color: "FF0000", bold: true, fontSize: 60 } }],
  });
  open(input);
  const rows = [...document.querySelectorAll(".pg-review-card .pg-review-row-change")].map((row) => row.textContent);
  expect(rows).toEqual(["テキストの文字サイズ18pt→60pt", "テキストの文字色濃色 1→#FF0000", "テキストの太字なし→あり"]);
});

it("opens one slide at a time, and Esc goes back to the list and then closes the review", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(input);
  document.querySelector<HTMLButtonElement>(".pg-review-open")!.click();
  expect(pane().dataset.mode).toBe("focus");
  expect(pane().querySelector(".pg-review-focus")).toBeTruthy();
  press("Escape");
  expect(pane().dataset.mode).toBeUndefined();
  expect(parts.later).not.toHaveBeenCalled();
  press("Escape");
  expect(parts.later).toHaveBeenCalledTimes(1);
});

it("moves the decision controls under the review when the editor is narrow (R13)", () => {
  const { root } = setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const wide = { width: 1200, height: 800, top: 0, left: 0, right: 1200, bottom: 800, x: 0, y: 0, toJSON: () => ({}) };
  const rect = vi.spyOn(root, "getBoundingClientRect").mockReturnValue(wide as DOMRect);
  open(input);
  expect(document.querySelector(".pg-aside .pg-review-panel")).toBeTruthy();
  expect(head().textContent).toBe("");
  rect.mockReturnValue({ ...wide, width: 480, right: 480 } as DOMRect);
  ui.openReview(input, handlers().review);
  expect(document.querySelector(".pg-review-bottom .pg-review-panel")).toBeTruthy();
  expect(pane().hasAttribute("data-narrow")).toBe(true);
  // The bottom bar keeps only what 案1's bar holds: the comment and the three buttons.
  expect(document.querySelector(".pg-review-panel .pg-review-comment")).toBeTruthy();
  expect(panelButtons()).toEqual(["すべて反映", "差し戻す", "あとで確認"]);
  // The check list is not repeated: each card carries its own checkbox.
  expect(checkboxes()).toEqual([]);
  expect(document.querySelectorAll('.pg-review-card input[type="checkbox"]').length).toBe(2);
  // What the proposal says moves above the cards.
  expect(head().textContent).toContain("ノート");
  expect(head().nextElementSibling?.className).toBe("pg-review-card");
});

it("brings the decision controls back to the AI tab when the editor widens under a review that opened narrow (R13)", () => {
  // The review follows the editor's width through a ResizeObserver, which happy-dom never calls back.
  const resized: (() => void)[] = [];
  const view = document.defaultView!;
  const Observer = view.ResizeObserver;
  view.ResizeObserver = class {
    constructor(callback: ResizeObserverCallback) {
      resized.push(() => callback([], this as unknown as ResizeObserver));
    }
    observe() {}
    unobserve() {}
    disconnect() {}
  } as unknown as typeof ResizeObserver;
  try {
    const { root } = setup();
    const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
    const wide = { width: 1200, height: 800, top: 0, left: 0, right: 1200, bottom: 800, x: 0, y: 0, toJSON: () => ({}) };
    const rect = vi.spyOn(root, "getBoundingClientRect").mockReturnValue({ ...wide, width: 480, right: 480 } as DOMRect);
    open(input);
    expect(document.querySelector(".pg-review-bottom .pg-review-panel")).toBeTruthy();
    expect(root.dataset.inspectorCollapsed).toBe("true");
    rect.mockReturnValue(wide as DOMRect);
    for (const callback of resized) callback();
    expect(pane().hasAttribute("data-narrow")).toBe(false);
    expect(document.querySelector(".pg-aside .pg-review-panel")).toBeTruthy();
    expect(panelButtons()).toEqual(["すべて外す", "スライド1「一枚目」", "すべて反映", "差し戻す", "あとで確認"]);
    expect(head().textContent).toBe("");
    expect(root.dataset.inspectorCollapsed).toBe("false");
    expect(tab("AI").getAttribute("aria-selected")).toBe("true");
    expect(ui.aside.hasAttribute("data-reviewing")).toBe(true);
  } finally {
    view.ResizeObserver = Observer;
  }
});

/** The disclosure of each card's change rows, by the unit of the card: its words, whether it is open, and its rows. */
function disclosures() {
  return [...document.querySelectorAll<HTMLElement>(".pg-review-card")].map((card) => {
    const toggle = card.querySelector<HTMLButtonElement>(".pg-review-card-head button[aria-expanded]");
    const rows = card.querySelector<HTMLElement>(".pg-review-rows");
    return {
      unit: card.dataset.unit,
      label: toggle?.textContent,
      open: toggle?.getAttribute("aria-expanded"),
      rows: rows && !rows.hidden ? [...rows.querySelectorAll(".pg-review-row-change")].map((row) => row.textContent) : [],
    };
  });
}
const disclosure = (unit: string) =>
  document.querySelector<HTMLButtonElement>(`.pg-review-card[data-unit="${unit}"] .pg-review-card-head button[aria-expanded]`)!;

it("folds each card's change rows under its count until the person opens them, and keeps them so through a revision", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(input);
  expect(disclosures()).toEqual([
    { unit: "slide:s1", label: "▸変更 1件", open: "false", rows: [] },
    { unit: "slide:s2", label: "▸変更 1件", open: "false", rows: [] },
  ]);
  const toggle = disclosure("slide:s1");
  expect(toggle.getAttribute("aria-controls")).toBe(document.querySelector('.pg-review-card[data-unit="slide:s1"] .pg-review-rows')!.id);
  toggle.click();
  expect(disclosures()).toEqual([
    { unit: "slide:s1", label: "▾変更 1件", open: "true", rows: ["ノート（なし）→一つ目"] },
    { unit: "slide:s2", label: "▸変更 1件", open: "false", rows: [] },
  ]);
  // A revision swaps in place: the card that stays keeps its rows open, and the one it adds starts closed.
  const revision = proposed({ label: "直す", revises: input, edits: [notes("s1", "書き直した"), notes("s2", "二つ目")] });
  ui.updateReview(revision);
  expect(disclosures().map(({ unit, open, rows }) => ({ unit, open, rows }))).toEqual([
    { unit: "slide:s1", open: "true", rows: ["ノート（なし）→書き直した"] },
    { unit: "slide:s2", open: "false", rows: [] },
  ]);
  disclosure("slide:s1").click();
  expect(disclosures().map(({ open }) => open)).toEqual(["false", "false"]);
  // The next review starts with every card closed.
  disclosure("slide:s2").click();
  open(proposed({ label: "別", edits: [notes("s2", "別")] }));
  expect(disclosures().map(({ open }) => open)).toEqual(["false"]);
});

it("shows the change rows of the slide the one-slide view shows, open, as it moves and switches sides", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(input);
  const band = () =>
    [...document.querySelectorAll(".pg-review-focus .pg-review-focus-rows:not([hidden]) .pg-review-row-change")].map(
      (row) => row.textContent,
    );
  document.querySelectorAll<HTMLButtonElement>(".pg-review-open")[1]!.click();
  expect(band()).toEqual(["ノート（なし）→一つ目"]);
  press("ArrowRight");
  expect(band()).toEqual(["ノート（なし）→二つ目"]);
  press(" ");
  expect(document.querySelector('.pg-review-sides button[aria-pressed="true"]')?.textContent).toBe("変更前");
  expect(band()).toEqual(["ノート（なし）→二つ目"]);
  // The cards keep their own state: they stay closed behind the view.
  press("Escape");
  expect(disclosures().map(({ open }) => open)).toEqual(["false", "false"]);
});

it("says when the proposal arrived", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  open(input);
  expect(document.querySelector(".pg-review-kicker")?.textContent).toBe("確認中の提案 · 10:42 に届きました");
});

it("shows the decision panel alone in the AI tab while the review holds it", () => {
  setup();
  const own = document.createElement("div");
  own.textContent = "ホストの一覧";
  ui.aside.append(own);
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  open(input);
  expect(ui.aside.hasAttribute("data-reviewing")).toBe(true);
  expect(ui.aside.querySelector(".pg-review-panel")).toBeTruthy();
  ui.closeReview();
  expect(ui.aside.hasAttribute("data-reviewing")).toBe(false);
  expect(own.isConnected).toBe(true);
});

const comment = () => document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!;
const unitRows = () => [...document.querySelectorAll<HTMLElement>(".pg-review-panel .pg-review-unit")];
const currentRow = () => document.querySelector<HTMLElement>(".pg-review-panel .pg-review-unit[data-current]")?.textContent ?? "";
const banner = () => document.querySelector<HTMLElement>(".pg-review-banner:not([hidden])")?.textContent ?? "";
/** A key pressed on the control that has the focus. */
const pressFocused = (key: string) =>
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }));
const toggle = (box: HTMLInputElement) => {
  box.checked = !box.checked;
  box.dispatchEvent(new Event("change"));
};

it("starts the next review with an empty comment, so that one proposal's comment never reaches another", () => {
  setup();
  const first = proposed({ label: "一つ目", edits: [notes("s1", "一つ目")] });
  open(first);
  comment().value = "for the first only";
  ui.closeReview();
  const second = proposed({ label: "二つ目", edits: [notes("s2", "二つ目")] });
  const parts = open(second);
  expect(comment().value).toBe("");
  primary().click();
  expect(parts.accepted).toEqual([{ id: second.id, version: ui.canvas.editor.version }]);
  // A review that opens over another one starts empty too.
  comment().value = "for the second only";
  open(first);
  expect(comment().value).toBe("");
});

it("keeps the focus where the person is while the panel and the cards are drawn again, so Esc and H keep working", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const parts = open(input);
  // A checkbox of the panel, toggled from the keyboard.
  const box = checkboxes()[1]!;
  box.focus();
  toggle(box);
  expect(document.activeElement).toBe(box);
  pressFocused("h");
  expect(pane().dataset.outlines).toBe("hidden");
  // A checkbox of a card.
  const card = document.querySelectorAll<HTMLInputElement>('.pg-review-card input[type="checkbox"]')[1]!;
  card.focus();
  toggle(card);
  expect(document.activeElement).toBe(card);
  // The comment, while the list scrolls to another card and while a revision arrives.
  comment().focus();
  const [one, two] = [...document.querySelectorAll<HTMLElement>(".pg-review-card")];
  vi.spyOn(one!, "getBoundingClientRect").mockReturnValue({ top: -400, bottom: 10 } as DOMRect);
  vi.spyOn(two!, "getBoundingClientRect").mockReturnValue({ top: 10, bottom: 400 } as DOMRect);
  document.querySelector(".pg-review-list")!.dispatchEvent(new Event("scroll"));
  expect(currentRow()).toContain("スライド2");
  expect(document.activeElement).toBe(comment());
  const revision = proposed({ label: "直す", revises: input, edits: [notes("s1", "一つ目"), notes("s2", "書き直した")] });
  ui.updateReview(revision);
  expect(document.activeElement).toBe(comment());
  // A card's slide button gets the focus back in the card drawn again.
  const opener = document.querySelectorAll<HTMLButtonElement>(".pg-review-card .pg-review-open")[1]!;
  opener.focus();
  const again = proposed({ label: "もう一度", revises: revision, edits: [notes("s1", "書き直した一つ目"), notes("s2", "書き直した")] });
  ui.updateReview(again);
  expect(document.activeElement?.closest(".pg-review-open")).toBe(document.querySelectorAll(".pg-review-card .pg-review-open")[1]);
  document.querySelectorAll<HTMLInputElement>('.pg-review-card input[type="checkbox"]')[0]!.focus();
  pressFocused("Escape");
  expect(parts.later).toHaveBeenCalledTimes(1);
});

it("ignores Esc while an accept runs, and says so when the accept is refused (B2)", async () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const later = vi.fn();
  let resolve!: (result: { ok: boolean; revised?: boolean }) => void;
  ui.openReview(input, {
    accept: () => new Promise((r) => (resolve = r)),
    reject: () => ({ ok: true }),
    later,
  });
  primary().click();
  expect(primary().textContent).toBe("反映中…");
  press("Escape");
  expect(later).not.toHaveBeenCalled();
  resolve({ ok: false, revised: true });
  await vi.waitFor(() => expect(banner()).toContain("反映しませんでした"));
  expect(ui.reviewId).toBe(input.id);
});

/**
 * A browser takes the focus from a button that becomes disabled, as the button pressed for a decision does while the
 * decision runs, and leaves it on the body. happy-dom keeps it there, so the handler moves it as the browser would.
 */
const dropFocus = () => {
  const sink = document.createElement("input");
  document.body.append(sink);
  sink.focus();
  sink.remove();
};

it("keeps the keyboard in the review when an asynchronous decision fails, so Esc and H keep working", async () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const later = vi.fn();
  ui.openReview(input, {
    accept: async () => {
      dropFocus();
      await Promise.resolve();
      return { ok: false };
    },
    reject: async () => {
      dropFocus();
      await Promise.resolve();
      return { ok: false };
    },
    later,
  });
  for (const decide of [() => primary(), () => button("差し戻す")!]) {
    decide().focus();
    decide().click();
    await vi.waitFor(() => expect(decide().disabled).toBe(false));
    expect(document.activeElement).toBe(decide());
  }
  pressFocused("h");
  expect(pane().dataset.outlines).toBe("hidden");
  pressFocused("Escape");
  expect(later).toHaveBeenCalledTimes(1);
});

it("gives the keyboard back to the canvas when the review closes with the focus in it", async () => {
  const { root } = setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  ui.openReview(input, {
    accept: async () => {
      dropFocus();
      await Promise.resolve();
      ui.closeReview();
      return { ok: true };
    },
    reject: () => ({ ok: true }),
    later: () => ui.closeReview(),
  });
  primary().focus();
  primary().click();
  await vi.waitFor(() => expect(ui.reviewId).toBeUndefined());
  expect(document.activeElement).toBe(root.querySelector(".pg-canvas"));
  // A review closed while the person types elsewhere leaves the focus there.
  const prompt = document.createElement("textarea");
  document.body.append(prompt);
  open(input);
  prompt.focus();
  ui.closeReview();
  expect(document.activeElement).toBe(prompt);
});

it("moves the highlight and the slide list's selection to the slide the one-slide view shows, without moving the canvas", () => {
  const { root } = setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(input);
  const pressed = () => root.querySelector<HTMLElement>('.pg-thumb[aria-pressed="true"]')?.dataset.slideId;
  expect(pressed()).toBe("s1");
  document.querySelectorAll<HTMLButtonElement>(".pg-review-open")[0]!.click();
  press("ArrowRight");
  expect(document.querySelector(".pg-review-focus h3")?.textContent).toContain("スライド2");
  expect(currentRow()).toContain("スライド2");
  expect(pressed()).toBe("s2");
  // A revision that arrives meanwhile keeps both on the shown slide.
  const revision = proposed({ label: "直す", revises: input, edits: [notes("s1", "書き直した"), notes("s2", "二つ目")] });
  ui.updateReview(revision);
  expect(currentRow()).toContain("スライド2");
  expect(pressed()).toBe("s2");
  press("Escape");
  document.querySelectorAll<HTMLButtonElement>(".pg-review-unit-link")[0]!.click();
  expect(pressed()).toBe("s1");
  expect(ui.canvas.state.slideId).toBe("s1");
  ui.closeReview();
  expect(pressed()).toBe("s1");
});

it("titles the card of the slides' order by the order alone, which its rows and slides show", () => {
  setup();
  const input = proposed({ label: "並べ替える", edits: [{ type: "moveSlide", slideId: "s2", index: 0 }] });
  open(input);
  expect([...document.querySelectorAll(".pg-review-card-title")].map((title) => title.textContent)).toEqual(["スライドの順序"]);
  expect(unitRows().map((row) => row.querySelector(".pg-review-unit-link")?.textContent)).toEqual(["スライドの順序"]);
});

it("lists every change of a slide, its own settings and an element's format next to its text included", () => {
  setup();
  const input = proposed({
    label: "隠して直す",
    edits: [
      { type: "setSlideProps", slideId: "s1", props: { hidden: true } },
      { type: "setPlainText", elementId: "s1-text", text: "直した" },
      { type: "setElementProps", elementId: "s1-text", props: { frame: createFrame(500000, 500000, 3000000, 600000) } },
    ],
  });
  open(input);
  const rows = [...document.querySelectorAll(".pg-review-card .pg-review-row-change")].map((row) => row.textContent);
  expect(rows).toEqual(["スライドの表示表示→非表示", "テキストの文字一枚目→直した", "テキスト書式や位置"]);
  expect(document.querySelector(".pg-review-card .pg-review-count")?.textContent).toBe("変更 3件");
});

it("opens the next review at the top of its list", () => {
  setup();
  const first = proposed({ label: "一つ目", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(first);
  const list = document.querySelector<HTMLElement>(".pg-review-list")!;
  list.scrollTop = 300;
  const second = proposed({ label: "二つ目", edits: [notes("s2", "別の二つ目")] });
  open(second);
  expect(list.scrollTop).toBe(0);
});

it("says in the editor's words that a decision failed when the host's handler throws", async () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目")] });
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  ui.openReview(input, {
    accept: () => {
      throw new Error("Proposal p1 is pending.");
    },
    reject: () => ({ ok: true }),
    later: vi.fn(),
  });
  primary().click();
  await vi.waitFor(() => expect(banner()).toBe("反映できませんでした。もう一度お試しください。"));
  expect(error).toHaveBeenCalled();
});

it("folds a long request and explanation to three lines until the person reads on", async () => {
  setup();
  const input = proposed({
    label: "ノート",
    request: "長い依頼".repeat(40),
    summary: "長い説明".repeat(40),
    edits: [notes("s1", "一つ目")],
  });
  const proto = Object.getPrototypeOf(document.createElement("span")) as HTMLElement;
  vi.spyOn(proto, "scrollHeight", "get").mockReturnValue(120);
  vi.spyOn(proto, "clientHeight", "get").mockReturnValue(54);
  open(input);
  const more = () =>
    [...document.querySelectorAll<HTMLButtonElement>(".pg-review-panel button")].filter((b) => b.textContent === "続きを読む" && !b.hidden);
  await vi.waitFor(() => expect(more()).toHaveLength(2));
  more()[0]!.click();
  expect(document.querySelector(".pg-review-clamp")!.hasAttribute("data-expanded")).toBe(true);
  expect(more()).toHaveLength(1);
});

it("keeps the card the person asked for current when the list cannot scroll it to the top", () => {
  setup();
  const input = proposed({ label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(input);
  const list = document.querySelector<HTMLElement>(".pg-review-list")!;
  const [one, two] = [...document.querySelectorAll<HTMLElement>(".pg-review-card")];
  // Both cards fit in the list, so showing the second one scrolls it only a little and the first stays on top.
  vi.spyOn(list, "getBoundingClientRect").mockReturnValue({ top: 0, bottom: 800 } as DOMRect);
  vi.spyOn(one!, "getBoundingClientRect").mockReturnValue({ top: 0, bottom: 400 } as DOMRect);
  vi.spyOn(two!, "getBoundingClientRect").mockReturnValue({ top: 400, bottom: 790 } as DOMRect);
  document.querySelectorAll<HTMLButtonElement>(".pg-review-unit-link")[1]!.click();
  list.dispatchEvent(new Event("scroll"));
  expect(currentRow()).toContain("スライド2");
  // Once the person scrolls it out of view, the list follows the scroll again.
  vi.spyOn(two!, "getBoundingClientRect").mockReturnValue({ top: 900, bottom: 1290 } as DOMRect);
  list.dispatchEvent(new Event("scroll"));
  expect(currentRow()).toContain("スライド1");
});

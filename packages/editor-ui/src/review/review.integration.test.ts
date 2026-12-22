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
import { createProposalSession, reviewInput } from "@ptica/llm-tools";
import { afterEach, expect, it, vi } from "vitest";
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
  const proposals = createProposalSession({ now: () => ARRIVED });
  ui = new StandardEditor(root, { deck, createEditor: proposals.createEditor });
  return { root, proposals };
}

type Session = ReturnType<typeof createProposalSession>;

function propose(proposals: Session, input: Record<string, unknown>): string {
  proposals.tools.execute("read_deck", {});
  const result = proposals.tools.execute("propose_edits", { baseVersion: ui.canvas.editor.version, ...input });
  expect(result.isError, result.content).toBe(false);
  return proposals.tools.pending().at(-1)!.id;
}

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

function open(proposals: Session, id: string): ReturnType<typeof handlers> {
  const parts = handlers();
  ui.openReview(reviewInput(proposals.tools, id)!, parts.review);
  return parts;
}

it("locks the editor while the user reviews and gives it back when the review closes", () => {
  const { root, proposals } = setup();
  tab("ノート").click();
  const id = propose(proposals, { label: "ノートを書く", edits: [notes("s1", "はじめに")] });
  const parts = open(proposals, id);
  expect(root.dataset.review).toBe(id);
  expect(ui.reviewId).toBe(id);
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
  const { root, proposals } = setup();
  ui.canvas.execute([notes("s2", "the person's own note")] as never, "ノート");
  ui.canvas.select(["s1-text"]);
  ui.canvas.clipboard.copySelection();
  ui.canvas.copyFormat();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  open(proposals, id);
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
  const { root, proposals } = setup();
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
  open(proposals, propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] }));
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
  const { root, proposals } = setup();
  const toggle = root.querySelector<HTMLButtonElement>('[data-panel-toggle="inspectorCollapsed"]')!;
  const tooltip = toggle.title;
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const rect = { width: 1200, height: 800, top: 0, left: 0, right: 1200, bottom: 800, x: 0, y: 0, toJSON: () => ({}) };
  const size = vi.spyOn(root, "getBoundingClientRect").mockReturnValue(rect as DOMRect);
  // Wide, with the panel closed: the review opens it for its controls and closes it again.
  toggle.click();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  open(proposals, id);
  expect(root.dataset.inspectorCollapsed).toBe("false");
  expect(toggle.title).not.toBe(tooltip);
  ui.closeReview();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  expect(toggle.title).toBe(tooltip);
  // Narrow, where the panel would cover the slide: closing the review leaves it closed.
  size.mockReturnValue({ ...rect, width: 480, right: 480 } as DOMRect);
  open(proposals, id);
  expect(root.dataset.inspectorCollapsed).toBe("true");
  ui.closeReview();
  expect(root.dataset.inspectorCollapsed).toBe("true");
  expect(tab("デザイン").getAttribute("aria-selected")).toBe("true");
  // Open while wide, narrow by the time the review ends, as when the next review opens in a narrowed window: the panel
  // would now cover the slide, so it stays closed.
  size.mockReturnValue(rect as DOMRect);
  toggle.click();
  open(proposals, id);
  expect(root.dataset.inspectorCollapsed).toBe("false");
  size.mockReturnValue({ ...rect, width: 480, right: 480 } as DOMRect);
  open(proposals, propose(proposals, { label: "二つ目", edits: [notes("s2", "二つ目")] }));
  expect(root.dataset.inspectorCollapsed).toBe("true");
  ui.closeReview();
  expect(root.dataset.inspectorCollapsed).toBe("true");
});

it("applies only the units the user kept, with their comment", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "両方", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const parts = open(proposals, id);
  expect(cards()).toEqual(["slide:s1", "slide:s2"]);
  expect(primary().textContent).toBe("すべて反映");
  const second = checkboxes()[1]!;
  second.checked = false;
  second.dispatchEvent(new Event("change"));
  expect(primary().textContent).toBe("選んだ 1 件を反映");
  document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "二枚目は今のままで";
  primary().click();
  expect(parts.accepted).toEqual([{ id, version: ui.canvas.editor.version, units: ["slide:s1"], comment: "二枚目は今のままで" }]);
});

it("refuses to apply nothing and says what to do", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(proposals, id);
  const box = checkboxes()[0]!;
  box.checked = false;
  box.dispatchEvent(new Event("change"));
  expect(primary().disabled).toBe(true);
  expect(document.querySelector(".pg-review-hint")?.textContent).toContain("選んでください");
  primary().click();
  expect(parts.accepted).toEqual([]);
});

it("sends the proposal back with the comment", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(proposals, id);
  document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "別の案で";
  button("差し戻す")!.click();
  expect(parts.rejected).toEqual([{ ids: [id], comment: "別の案で" }]);
});

it("swaps a revision in place, keeping the comment and the checks, and marks what the revision changed", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const parts = open(proposals, id);
  const second = checkboxes()[1]!;
  second.checked = false;
  second.dispatchEvent(new Event("change"));
  document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "書きかけ";
  const revision = propose(proposals, { label: "言い回しを直す", proposalId: id, edits: [notes("s2", "書き直した二つ目")] });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  expect(ui.reviewId).toBe(revision);
  expect(document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value).toBe("書きかけ");
  expect(checkboxes().map((box) => box.checked)).toEqual([true, false]);
  expect(document.querySelector(".pg-review-notice")?.textContent).toContain("改訂");
  expect([...document.querySelectorAll(".pg-review-unit")].map((unit) => unit.textContent)).toContainEqual(
    expect.stringContaining("改訂で変わった"),
  );
  // The accept names the revision, never the version the user first saw (D10).
  primary().click();
  expect(parts.accepted[0]?.id).toBe(revision);
});

it("keeps the review open and stops the accept when the proposal no longer applies", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  open(proposals, id);
  proposals.tools.execute("withdraw_proposal", { proposalId: id, reason: "The request changed." });
  ui.updateReview(reviewInput(proposals.tools, id)!);
  expect(ui.reviewId).toBe(id);
  expect(cards()).toEqual(["slide:s1"]);
  expect(document.querySelector(".pg-review-warn")?.textContent).toContain("取り下げました");
  expect(primary().disabled).toBe(true);
  expect(button("閉じる")).toBeTruthy();
});

it("says why a proposal that the user's own editing broke cannot be applied", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s2", "二つ目")] });
  open(proposals, id);
  // The review locks the canvas, so the person's edit reaches the document the way a host's does, such as an undo in
  // VS Code.
  ui.canvas.editor.transact({ operations: [{ type: "deleteSlide", slideId: "s2" }], origin: "user", label: "スライドの削除" });
  ui.updateReview(reviewInput(proposals.tools, id)!);
  // The reason is written from the cause, never from the conflicts the tools report to the agent in English (A3).
  expect(document.querySelector(".pg-review-banner")?.textContent).toBe(
    "あなたの編集と同じ箇所を変えていたため、今の文書には反映できません。AI に作り直しを頼むか、閉じてください。",
  );
  expect(primary().disabled).toBe(true);
});

it("names the proposal whose accept left this one unusable", () => {
  const { proposals } = setup();
  const mine = propose(proposals, { label: "ノートを書く", edits: [notes("s1", "一つ目")] });
  const other = propose(proposals, { label: "別の言い方にする", edits: [notes("s1", "別の案")] });
  open(proposals, mine);
  proposals.accept(other);
  ui.updateReview(reviewInput(proposals.tools, mine)!);
  expect(document.querySelector(".pg-review-banner")?.textContent).toBe(
    "「別の言い方にする」を反映したため、この提案は今の文書には反映できません。AI に作り直しを頼むか、閉じてください。",
  );
});

it("shows a warning when the accept was refused because a revision arrived first", async () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = handlers();
  ui.openReview(reviewInput(proposals.tools, id)!, { ...parts.review, accept: () => ({ ok: false, revised: true }) });
  primary().click();
  await vi.waitFor(() => expect(document.querySelector(".pg-review-warn")?.textContent).toContain("改訂"));
  expect(primary().disabled).toBe(false);
});

it("says that it did not apply when the document changed after the review was drawn", async () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = handlers();
  ui.openReview(reviewInput(proposals.tools, id)!, { ...parts.review, accept: () => ({ ok: false, changed: true }) });
  primary().click();
  await vi.waitFor(() =>
    expect(document.querySelector(".pg-review-warn")?.textContent).toBe(
      "反映しませんでした。押したときに文書が変わっていたためです。今の内容を確かめてから、もう一度反映してください。",
    ),
  );
  expect(primary().disabled).toBe(false);
});

it("outlines the changes until the switch or the H key turns them off", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "文字を変える",
    edits: [{ type: "setPlainText", elementId: "s1-text", text: "書き直し" }],
  });
  open(proposals, id);
  const view = pane();
  expect(view.dataset.outlines).toBe("shown");
  expect(view.querySelectorAll(".pg-review-changed").length).toBeGreaterThan(0);
  document.querySelector<HTMLButtonElement>(".pg-review-switch")!.click();
  expect(view.dataset.outlines).toBe("hidden");
  press("h");
  expect(view.dataset.outlines).toBe("shown");
});

it("marks an added element with its own outline", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "図形を足す",
    edits: [{ type: "addShape", slideId: "s1", id: "added", geometry: "rect", rect: { x: 10, y: 10, width: 50, height: 20 } }],
  });
  open(proposals, id);
  expect(document.querySelectorAll(".pg-review-added").length).toBe(1);
});

it("lists and outlines a change of the stacking order, also when it is the whole proposal", () => {
  const { proposals } = setup((deck) =>
    deck.slides[0]!.elements.push(
      createTextBox("s1-box", createFrame(0, 700000, 3000000, 600000), createTextBody([createParagraph([createTextRun("箱")])])),
    ),
  );
  const id = propose(proposals, { label: "前に出す", edits: [{ type: "reorderElements", elementIds: ["s1-text"], order: "front" }] });
  open(proposals, id);
  const rows = [...document.querySelectorAll(".pg-review-card .pg-review-row-change")].map((row) => row.textContent);
  expect(rows).toEqual(["テキストの重なり順最背面→最前面"]);
  expect(document.querySelector(".pg-review-card .pg-review-count")?.textContent).toBe("変更 1件");
  const outlined = [...pane().querySelectorAll(".pg-review-changed")].map((node) => node.getAttribute("data-element-id"));
  expect(outlined).toContain("s1-text");
});

it("lists each value a format change sets, with its value before and after", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "目立たせる",
    edits: [{ type: "setTextStyle", target: { elementId: "s1-text" }, style: { color: "FF0000", bold: true, fontSize: 60 } }],
  });
  open(proposals, id);
  const rows = [...document.querySelectorAll(".pg-review-card .pg-review-row-change")].map((row) => row.textContent);
  expect(rows).toEqual(["テキストの文字サイズ18pt→60pt", "テキストの文字色濃色 1→#FF0000", "テキストの太字なし→あり"]);
});

it("opens one slide at a time, and Esc goes back to the list and then closes the review", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(proposals, id);
  document.querySelector<HTMLButtonElement>(".pg-review-open")!.click();
  expect(pane().dataset.mode).toBe("focus");
  expect(pane().querySelector(".pg-review-focus")).toBeTruthy();
  press("Escape");
  expect(pane().dataset.mode).toBeUndefined();
  expect(parts.later).not.toHaveBeenCalled();
  press("Escape");
  expect(parts.later).toHaveBeenCalledTimes(1);
});

it("chooses between the alternatives of one proposal and applies the one the user picked", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "二つの案",
    variants: [
      { label: "短く", edits: [notes("s1", "短い")] },
      { label: "長く", edits: [notes("s1", "長いほうの案")] },
    ],
  });
  const parts = open(proposals, id);
  expect(document.querySelectorAll(".pg-review-choice").length).toBe(2);
  expect(primary().textContent).toBe("短くを反映");
  const second = document.querySelectorAll<HTMLInputElement>('.pg-review-choice input[type="radio"]')[1]!;
  second.checked = true;
  second.dispatchEvent(new Event("change"));
  expect(primary().textContent).toBe("長くを反映");
  primary().click();
  expect(parts.accepted[0]).toMatchObject({ id, variant: 1 });
});

it("compares two proposals that change the same slide and sends both back together", () => {
  const { proposals } = setup();
  const first = propose(proposals, { label: "短く", edits: [notes("s1", "短い")] });
  const second = propose(proposals, { label: "数字で", edits: [notes("s1", "1.2倍")] });
  const parts = open(proposals, first);
  expect(document.querySelector(".pg-review-bar")?.textContent).toContain("比較中");
  expect(document.querySelectorAll(".pg-review-choice").length).toBe(2);
  button("両方差し戻す")!.click();
  expect(parts.rejected).toEqual([{ ids: [first, second] }]);
});

it("applies a continuation together with the proposal it builds on, without a partial choice", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "一枚目", edits: [notes("s1", "一つ目")] });
  const next = propose(proposals, { label: "二枚目", after: base, edits: [notes("s2", "二つ目")] });
  const parts = open(proposals, next);
  expect(primary().textContent).toBe("2件まとめて反映");
  expect(checkboxes()).toHaveLength(2);
  expect(checkboxes().every((box) => box.disabled && box.checked)).toBe(true);
  primary().click();
  expect(parts.accepted).toEqual([{ id: next, version: ui.canvas.editor.version }]);
});

it("moves the decision controls under the review when the editor is narrow (R13)", () => {
  const { root, proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const wide = { width: 1200, height: 800, top: 0, left: 0, right: 1200, bottom: 800, x: 0, y: 0, toJSON: () => ({}) };
  const rect = vi.spyOn(root, "getBoundingClientRect").mockReturnValue(wide as DOMRect);
  open(proposals, id);
  expect(document.querySelector(".pg-aside .pg-review-panel")).toBeTruthy();
  expect(head().textContent).toBe("");
  rect.mockReturnValue({ ...wide, width: 480, right: 480 } as DOMRect);
  ui.openReview(reviewInput(proposals.tools, id)! as ReviewInput, handlers().review);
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
    const { root, proposals } = setup();
    const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
    const wide = { width: 1200, height: 800, top: 0, left: 0, right: 1200, bottom: 800, x: 0, y: 0, toJSON: () => ({}) };
    const rect = vi.spyOn(root, "getBoundingClientRect").mockReturnValue({ ...wide, width: 480, right: 480 } as DOMRect);
    open(proposals, id);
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
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(proposals, id);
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
  const revision = propose(proposals, { label: "直す", proposalId: id, edits: [notes("s1", "書き直した"), notes("s2", "二つ目")] });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  expect(disclosures().map(({ unit, open, rows }) => ({ unit, open, rows }))).toEqual([
    { unit: "slide:s1", open: "true", rows: ["ノート（なし）→書き直した"] },
    { unit: "slide:s2", open: "false", rows: [] },
  ]);
  disclosure("slide:s1").click();
  expect(disclosures().map(({ open }) => open)).toEqual(["false", "false"]);
  // The next review starts with every card closed.
  disclosure("slide:s2").click();
  open(proposals, propose(proposals, { label: "別", edits: [notes("s2", "別")] }));
  expect(disclosures().map(({ open }) => open)).toEqual(["false"]);
});

it("folds the rows of a comparison under what the proposals both change", () => {
  const { proposals } = setup();
  const first = propose(proposals, { label: "短く", edits: [notes("s1", "短い")] });
  propose(proposals, { label: "数字で", edits: [notes("s1", "1.2倍")] });
  open(proposals, first);
  expect(disclosures()).toEqual([{ unit: "slide:s1", label: "▸重なる要素: ノート", open: "false", rows: [] }]);
  disclosure("slide:s1").click();
  expect(disclosures()[0]).toMatchObject({ open: "true", rows: ["ノート（なし）→短い"] });
});

it("folds the rows of a chain, numbered by step, under its count", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "一枚目", edits: [notes("s1", "一つ目")] });
  const next = propose(proposals, { label: "続き", after: base, edits: [notes("s1", "一つ目と続き")] });
  open(proposals, next);
  expect(disclosures()).toEqual([{ unit: "slide:s1", label: "▸変更 2件", open: "false", rows: [] }]);
  disclosure("slide:s1").click();
  expect(disclosures()[0]!.rows).toEqual(["1ノート（なし）→一つ目", "2ノート一つ目→一つ目と続き"]);
});

it("shows the change rows of the slide the one-slide view shows, open, as it moves and switches sides", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(proposals, id);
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
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  open(proposals, id);
  expect(document.querySelector(".pg-review-kicker")?.textContent).toBe("確認中の提案 · 10:42 に届きました");
});

it("switches the one-slide view between the document and each alternative", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "二つの案",
    variants: [
      { label: "短く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "短い" }] },
      { label: "長く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "長いほうの案" }] },
    ],
  });
  open(proposals, id);
  // The request belongs to the proposal, so it is not repeated under each alternative.
  expect(document.querySelectorAll(".pg-review-choice .pg-review-muted:not([hidden])").length).toBe(0);
  document.querySelector<HTMLButtonElement>(".pg-review-open")!.click();
  const sides = () => [...document.querySelectorAll(".pg-review-sides button")].map((side) => side.textContent);
  expect(sides()).toEqual(["変更前", "短く", "長く"]);
  const shown = () => document.querySelector<HTMLElement>(".pg-review-layer[data-active]")!.dataset.side;
  expect(shown()).toBe("before");
  press(" ");
  expect(shown()).toBe("choice:0");
  press(" ");
  expect(shown()).toBe("choice:1");
  expect(document.querySelector('.pg-review-layer[data-side="choice:1"]')!.textContent).toContain("長いほうの案");
  press(" ");
  expect(shown()).toBe("before");
});

it("draws the revision in the one-slide view when it arrives while a slide is open", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "文字を変える", edits: [{ type: "setPlainText", elementId: "s1-text", text: "はじめの案" }] });
  open(proposals, id);
  // The 変更後 side of the first card.
  document.querySelectorAll<HTMLButtonElement>(".pg-review-open")[1]!.click();
  const shown = () => document.querySelector('.pg-review-layer[data-side="choice:0"]')!.textContent;
  expect(shown()).toContain("はじめの案");
  const revision = propose(proposals, {
    label: "書き直す",
    proposalId: id,
    edits: [{ type: "setPlainText", elementId: "s1-text", text: "書き直した案" }],
  });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  // The view keeps the slide it was showing, with the slides of the revision instead of the released ones.
  expect(pane().dataset.mode).toBe("focus");
  expect(shown()).toContain("書き直した案");
  press("Escape");
  expect(pane().dataset.mode).toBeUndefined();
  expect(cards()).toEqual(["slide:s1"]);
});

it("shows the decision panel alone in the AI tab while the review holds it", () => {
  const { proposals } = setup();
  const own = document.createElement("div");
  own.textContent = "ホストの一覧";
  ui.aside.append(own);
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  open(proposals, id);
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
  const { proposals } = setup();
  const first = propose(proposals, { label: "一つ目", edits: [notes("s1", "一つ目")] });
  open(proposals, first);
  comment().value = "for the first only";
  ui.closeReview();
  const second = propose(proposals, { label: "二つ目", edits: [notes("s2", "二つ目")] });
  const parts = open(proposals, second);
  expect(comment().value).toBe("");
  primary().click();
  expect(parts.accepted).toEqual([{ id: second, version: ui.canvas.editor.version }]);
  // A review that opens over another one starts empty too.
  comment().value = "for the second only";
  open(proposals, first);
  expect(comment().value).toBe("");
});

it("keeps the focus where the person is while the panel and the cards are drawn again, so Esc and H keep working", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const parts = open(proposals, id);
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
  const revision = propose(proposals, { label: "直す", proposalId: id, edits: [notes("s2", "書き直した")] });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  expect(document.activeElement).toBe(comment());
  // A card's slide button gets the focus back in the card drawn again.
  const opener = document.querySelectorAll<HTMLButtonElement>(".pg-review-card .pg-review-open")[1]!;
  opener.focus();
  const again = propose(proposals, { label: "もう一度", proposalId: revision, edits: [notes("s1", "書き直した一つ目")] });
  ui.updateReview(reviewInput(proposals.tools, again)!);
  expect(document.activeElement?.closest(".pg-review-open")).toBe(document.querySelectorAll(".pg-review-card .pg-review-open")[1]);
  document.querySelectorAll<HTMLInputElement>('.pg-review-card input[type="checkbox"]')[0]!.focus();
  pressFocused("Escape");
  expect(parts.later).toHaveBeenCalledTimes(1);
});

it("lists the steps of a chain as the index, checked and fixed, and numbers each change with its step (K3-9)", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "書く", request: "ノートを書いて", edits: [notes("s1", "一つ目")] });
  const next = propose(proposals, {
    label: "直す",
    request: "文字も直して",
    after: base,
    edits: [{ type: "setPlainText", elementId: "s1-text", text: "直した" }, notes("s2", "二つ目")],
  });
  open(proposals, next);
  expect(checkboxes()).toHaveLength(2);
  expect(checkboxes().every((box) => box.checked && box.disabled)).toBe(true);
  expect(button("すべて外す")?.hidden).toBe(true);
  const steps = (unit: string) =>
    [...document.querySelectorAll(`.pg-review-card[data-unit="${unit}"] .pg-review-row-change`)].map((row) => row.textContent);
  expect(steps("slide:s1")).toEqual(["1ノート（なし）→一つ目", "2テキストの文字一枚目→直した"]);
  expect(steps("slide:s2")).toEqual(["2ノート（なし）→二つ目"]);
  document.querySelectorAll<HTMLButtonElement>(".pg-review-unit-link")[1]!.click();
  expect(currentRow()).toContain("スライド2");
});

it("names a chain by its steps in the bar and the panel, as the K3 board does", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "書く", request: "ノートを書いて", edits: [notes("s1", "一つ目")] });
  const next = propose(proposals, { label: "直す", request: "文字も直して", after: base, edits: [notes("s2", "二つ目")] });
  open(proposals, next);
  expect(document.querySelector(".pg-review-bar-title")?.textContent).toBe("続きの提案（2件）");
  expect(document.querySelector(".pg-review-bar-note")?.textContent).toBe("1 と 2 を合わせた結果を見せています");
  expect(document.querySelector(".pg-review-panel .pg-review-name")?.textContent).toBe("続きの提案（2件）");
  expect([...document.querySelectorAll(".pg-review-steps li")].map((step) => step.textContent)).toEqual([
    "書く「ノートを書いて」",
    "直す「文字も直して」 · 1 の上に作成",
  ]);
  expect(document.querySelector(".pg-review-panel .pg-review-notice")?.textContent).toBe(
    "続きの提案は、まとめて反映するか差し戻すかを選びます。1 だけを反映したいときは、AI タブの「1 だけを確認」から開きます。",
  );
});

it("says why at once when the host opens a proposal that is already blocked", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s2", "二つ目")] });
  ui.canvas.execute([{ type: "deleteSlide", slideId: "s2" }], "スライドの削除");
  const input = reviewInput(proposals.tools, id)!;
  expect(input.blocked?.reason).toBe("needs-rebuild");
  open(proposals, id);
  expect(banner()).toBe("あなたの編集と同じ箇所を変えていたため、今の文書には反映できません。AI に作り直しを頼むか、閉じてください。");
  expect(primary().disabled).toBe(true);
  expect(button("閉じる")).toBeTruthy();
});

it("offers only 閉じる once the agent withdrew the proposal, since nothing is left to send back (B3)", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  open(proposals, id);
  const reject = () =>
    [...document.querySelectorAll<HTMLButtonElement>(".pg-review-panel button")].find((b) => b.textContent === "差し戻す")!;
  expect(reject().hidden).toBe(false);
  const input = reviewInput(proposals.tools, id)!;
  ui.updateReview({ ...input, choices: [], blocked: { reason: "withdrawn", said: "やめた" } });
  expect(reject().hidden).toBe(true);
  expect(button("閉じる")).toBeTruthy();
  ui.updateReview({ ...input, choices: [], blocked: { reason: "base-withdrawn", base: "p0", title: "土台" } });
  expect(reject().hidden).toBe(true);
  // A proposal that the person's edit stopped can still go back, which tells the agent why.
  ui.updateReview({ ...input, choices: [], blocked: { reason: "needs-rebuild", cause: { kind: "humanEdit" } } });
  expect(reject().hidden).toBe(false);
});

it("keeps the checks from changing while the review cannot apply, and keeps what the withdrawn proposal said (B3)", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "ノート",
    request: "ノートを足して",
    summary: "二枚にノートを足しました。",
    edits: [notes("s1", "一つ目"), notes("s2", "二つ目")],
  });
  open(proposals, id);
  const cardBoxes = () => [...document.querySelectorAll<HTMLInputElement>('.pg-review-card input[type="checkbox"]')];
  const all = () =>
    [...document.querySelectorAll<HTMLButtonElement>(".pg-review-panel button")].find((b) => b.textContent === "すべて外す")!;
  expect([all().disabled, ...checkboxes().map((box) => box.disabled), ...cardBoxes().map((box) => box.disabled)]).toEqual([
    false,
    false,
    false,
    false,
    false,
  ]);
  proposals.tools.execute("withdraw_proposal", { proposalId: id, reason: "やめた" });
  ui.updateReview(reviewInput(proposals.tools, id)!);
  expect(banner()).toBe("AI がこの提案を取り下げました（やめた）。反映はできません。");
  expect([all().disabled, ...checkboxes().map((box) => box.disabled), ...cardBoxes().map((box) => box.disabled)]).toEqual([
    true,
    true,
    true,
    true,
    true,
  ]);
  all().click();
  toggle(cardBoxes()[0]!);
  expect(checkboxes().map((box) => box.checked)).toEqual([true, true]);
  // The person still sees what they were reviewing: when it arrived, what they asked and what the agent said.
  const panel = document.querySelector<HTMLElement>(".pg-review-panel")!.textContent;
  expect(document.querySelector(".pg-review-kicker")?.textContent).toBe("確認中の提案 · 10:42 に届きました");
  expect(panel).toContain("「ノートを足して」");
  expect(panel).toContain("二枚にノートを足しました。");
});

it("keeps the checks from changing once the person's own edit stopped the proposal", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(proposals, id);
  ui.canvas.editor.transact({ operations: [{ type: "deleteSlide", slideId: "s2" }], origin: "user", label: "スライドの削除" });
  ui.updateReview(reviewInput(proposals.tools, id)!);
  expect(banner()).toContain("あなたの編集と同じ箇所を変えていたため");
  expect(checkboxes().map((box) => box.disabled)).toEqual([true, true]);
  expect([...document.querySelectorAll<HTMLInputElement>('.pg-review-card input[type="checkbox"]')].map((box) => box.disabled)).toEqual([
    true,
    true,
  ]);
});

it("words a rebuild that the base caused by what became of the base", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  open(proposals, id);
  const blocked = (change: "revised" | "partially-accepted" | "needs-rebuild" | "accepted"): ReviewInput => ({
    ...reviewInput(proposals.tools, id)!,
    choices: [],
    blocked: { reason: "needs-rebuild", cause: { kind: "base", id: "p0", title: "土台", change } },
  });
  ui.updateReview(blocked("revised"));
  expect(banner()).toContain("土台の提案「土台」が改訂されたため");
  ui.updateReview(blocked("partially-accepted"));
  expect(banner()).toContain("土台の提案「土台」の一部だけを反映したため");
  ui.updateReview(blocked("needs-rebuild"));
  expect(banner()).toContain("土台の提案「土台」が作り直しになったため");
  ui.updateReview(blocked("accepted"));
  expect(banner()).toContain("土台の提案「土台」を反映した結果に合わなくなったため");
  ui.updateReview({ ...blocked("revised"), blocked: { reason: "base-withdrawn", base: "p0", title: "土台" } });
  expect(banner()).toBe("AI が土台の提案「土台」を取り下げたため、この提案も閉じました。反映はできません。");
});

it("ignores Esc while an accept runs, and says so when the accept is refused (B2)", async () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const later = vi.fn();
  let resolve!: (result: { ok: boolean; revised?: boolean }) => void;
  ui.openReview(reviewInput(proposals.tools, id)!, {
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
  expect(ui.reviewId).toBe(id);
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
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const later = vi.fn();
  ui.openReview(reviewInput(proposals.tools, id)!, {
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

it("keeps the keyboard in the review when sending one proposal back narrows a comparison", async () => {
  const { proposals } = setup();
  const mine = propose(proposals, { label: "短く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "短い" }] });
  const other = propose(proposals, { label: "長く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "長い" }] });
  const later = vi.fn();
  ui.openReview(reviewInput(proposals.tools, mine)!, {
    accept: () => ({ ok: true }),
    reject: async ({ ids }) => {
      dropFocus();
      await Promise.resolve();
      for (const id of ids) proposals.reject(id);
      ui.updateReview(reviewInput(proposals.tools, mine)!);
      return { ok: true };
    },
    later,
  });
  const drop = document.querySelector<HTMLButtonElement>('.pg-review-drop[aria-label="「長く」だけを差し戻す"]')!;
  drop.focus();
  drop.click();
  await vi.waitFor(() => expect(proposals.tools.proposalStatus(other).status).toBe("rejected"));
  await vi.waitFor(() => expect(primary().disabled).toBe(false));
  expect(document.activeElement).not.toBe(document.body);
  pressFocused("Escape");
  expect(later).toHaveBeenCalledTimes(1);
});

it("gives the keyboard back to the canvas when the review closes with the focus in it", async () => {
  const { root, proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  ui.openReview(reviewInput(proposals.tools, id)!, {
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
  open(proposals, id);
  prompt.focus();
  ui.closeReview();
  expect(document.activeElement).toBe(prompt);
});

it("checks a unit that a revision adds, and keeps cleared only what the person cleared (R12)", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const parts = open(proposals, id);
  const revision = propose(proposals, { label: "足す", proposalId: id, edits: [notes("s2", "二つ目")] });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  expect(checkboxes().map((box) => box.checked)).toEqual([true, true]);
  primary().click();
  expect(parts.accepted).toEqual([{ id: revision, version: ui.canvas.editor.version }]);
});

it("moves the highlight and the slide list's selection to the slide the one-slide view shows, without moving the canvas", () => {
  const { root, proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(proposals, id);
  const pressed = () => root.querySelector<HTMLElement>('.pg-thumb[aria-pressed="true"]')?.dataset.slideId;
  expect(pressed()).toBe("s1");
  document.querySelectorAll<HTMLButtonElement>(".pg-review-open")[0]!.click();
  press("ArrowRight");
  expect(document.querySelector(".pg-review-focus h3")?.textContent).toContain("スライド2");
  expect(currentRow()).toContain("スライド2");
  expect(pressed()).toBe("s2");
  // A revision that arrives meanwhile keeps both on the shown slide.
  const revision = propose(proposals, { label: "直す", proposalId: id, edits: [notes("s1", "書き直した")] });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  expect(currentRow()).toContain("スライド2");
  expect(pressed()).toBe("s2");
  press("Escape");
  document.querySelectorAll<HTMLButtonElement>(".pg-review-unit-link")[0]!.click();
  expect(pressed()).toBe("s1");
  expect(ui.canvas.state.slideId).toBe("s1");
  ui.closeReview();
  expect(pressed()).toBe("s1");
});

it("keeps the refused accept's warning through a revision until the next accept, and leads to what changed (B2)", async () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  const results = [{ ok: false, revised: true }, { ok: true }];
  ui.openReview(reviewInput(proposals.tools, id)!, { accept: () => results.shift()!, reject: () => ({ ok: true }), later: vi.fn() });
  primary().click();
  await vi.waitFor(() => expect(banner()).toContain("反映しませんでした"));
  const revision = propose(proposals, { label: "直す", proposalId: id, edits: [notes("s2", "書き直した")] });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  expect(banner()).toContain("反映しませんでした");
  document.querySelector<HTMLButtonElement>(".pg-review-banner button:not([hidden])")!.click();
  expect(document.querySelector(".pg-review-banner button")?.textContent).toBe("変わったスライドへ移る");
  expect(currentRow()).toContain("スライド2");
  primary().click();
  await vi.waitFor(() => expect(banner()).toBe(""));
});

it("marks a revision that changes the order of the slides or the deck", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "並べ替える",
    edits: [
      { type: "moveSlide", slideId: "s2", index: 0 },
      { type: "setTheme", colors: { accent1: "1F6FEB" } },
    ],
  });
  open(proposals, id);
  const revision = propose(proposals, {
    label: "戻して色だけ",
    proposalId: id,
    edits: [
      { type: "moveSlide", slideId: "s2", index: 1 },
      { type: "setTheme", colors: { accent1: "D74455" } },
    ],
  });
  ui.updateReview(reviewInput(proposals.tools, revision)!);
  const marked = unitRows().filter((row) => row.querySelector(".pg-pill:not([hidden])")?.textContent === "改訂で変わった");
  expect(marked.map((row) => row.textContent)).toContainEqual(expect.stringContaining("テーマ・レイアウト"));
});

it("titles a comparison's card with the slide's heading as it is now, whichever proposal is chosen", () => {
  const { proposals } = setup();
  const first = propose(proposals, { label: "短く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "短い見出し" }] });
  propose(proposals, { label: "数字で", edits: [{ type: "setPlainText", elementId: "s1-text", text: "1.2倍の見出し" }] });
  open(proposals, first);
  const title = () => document.querySelector(".pg-review-card-title")?.textContent;
  expect(title()).toBe("スライド1「一枚目」");
  [...document.querySelectorAll<HTMLButtonElement>(".pg-review-pick")].find((pick) => pick.textContent === "こちらにする")!.click();
  expect(title()).toBe("スライド1「一枚目」");
});

it("titles the card of the slides' order by the order alone, which its rows and slides show", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "並べ替える", edits: [{ type: "moveSlide", slideId: "s2", index: 0 }] });
  open(proposals, id);
  expect([...document.querySelectorAll(".pg-review-card-title")].map((title) => title.textContent)).toEqual(["スライドの順序"]);
  expect(unitRows().map((row) => row.querySelector(".pg-review-unit-link")?.textContent)).toEqual(["スライドの順序"]);
});

it("lists every change of a slide, its own settings and an element's format next to its text included", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "隠して直す",
    edits: [
      { type: "setSlideProps", slideId: "s1", props: { hidden: true } },
      { type: "setPlainText", elementId: "s1-text", text: "直した" },
      { type: "setElementProps", elementId: "s1-text", props: { frame: createFrame(500000, 500000, 3000000, 600000) } },
    ],
  });
  open(proposals, id);
  const rows = [...document.querySelectorAll(".pg-review-card .pg-review-row-change")].map((row) => row.textContent);
  expect(rows).toEqual(["スライドの表示表示→非表示", "テキストの文字一枚目→直した", "テキスト書式や位置"]);
  expect(document.querySelector(".pg-review-card .pg-review-count")?.textContent).toBe("変更 3件");
});

it("sends back every proposal it names when an overlap comparison stops applying", () => {
  const { proposals } = setup();
  const mine = propose(proposals, { label: "短く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "短い" }] });
  const other = propose(proposals, { label: "長く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "長い" }] });
  const parts = open(proposals, mine);
  proposals.tools.execute("withdraw_proposal", { proposalId: mine, reason: "The request changed." });
  ui.updateReview(reviewInput(proposals.tools, mine)!);
  button("両方差し戻す")!.click();
  expect(parts.rejected).toEqual([{ ids: [mine, other] }]);
});

it("names what overlapping proposals both change, and sends back one of them from its column (K2-6, K2-8)", async () => {
  const { proposals } = setup();
  const mine = propose(proposals, { label: "短く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "短い" }] });
  const other = propose(proposals, { label: "長く", edits: [{ type: "setPlainText", elementId: "s1-text", text: "長い" }] });
  const parts = open(proposals, mine);
  expect(document.querySelector(".pg-review-card .pg-review-count")?.textContent).toBe("重なる要素: テキスト");
  comment().value = "for both";
  const drop = document.querySelector<HTMLButtonElement>('.pg-review-drop[aria-label="「長く」だけを差し戻す"]')!;
  drop.click();
  // Only that proposal goes back, at once and without the comment, as its card's button does.
  expect(parts.rejected).toEqual([{ ids: [other] }]);
  proposals.reject(other);
  ui.updateReview(reviewInput(proposals.tools, mine)!);
  expect(ui.reviewId).toBe(mine);
  expect(document.querySelector(".pg-review-drop")).toBeNull();
  await vi.waitFor(() => expect(primary().textContent).toBe("すべて反映"));
  expect(comment().value).toBe("for both");
});

it("opens the next review at the top of its list", () => {
  const { proposals } = setup();
  const first = propose(proposals, { label: "一つ目", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(proposals, first);
  const list = document.querySelector<HTMLElement>(".pg-review-list")!;
  list.scrollTop = 300;
  const second = propose(proposals, { label: "二つ目", edits: [notes("s2", "別の二つ目")] });
  open(proposals, second);
  expect(list.scrollTop).toBe(0);
});

it("says in the editor's words that a decision failed when the host's handler throws", async () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目")] });
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  ui.openReview(reviewInput(proposals.tools, id)!, {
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
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "ノート",
    request: "長い依頼".repeat(40),
    summary: "長い説明".repeat(40),
    edits: [notes("s1", "一つ目")],
  });
  const proto = Object.getPrototypeOf(document.createElement("span")) as HTMLElement;
  vi.spyOn(proto, "scrollHeight", "get").mockReturnValue(120);
  vi.spyOn(proto, "clientHeight", "get").mockReturnValue(54);
  open(proposals, id);
  const more = () =>
    [...document.querySelectorAll<HTMLButtonElement>(".pg-review-panel button")].filter((b) => b.textContent === "続きを読む" && !b.hidden);
  await vi.waitFor(() => expect(more()).toHaveLength(2));
  more()[0]!.click();
  expect(document.querySelector(".pg-review-clamp")!.hasAttribute("data-expanded")).toBe(true);
  expect(more()).toHaveLength(1);
});

it("keeps the card the person asked for current when the list cannot scroll it to the top", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "ノート", edits: [notes("s1", "一つ目"), notes("s2", "二つ目")] });
  open(proposals, id);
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

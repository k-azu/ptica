// @vitest-environment happy-dom

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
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

function setup() {
  const deck = createEmptyDeck();
  deck.slides = [slide("s1", "一枚目"), slide("s2", "二枚目")];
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
  // The notice that follows an accept still undoes it while the next review is open, through the same step as Ctrl+Z.
  ui.canvas.undo();
  expect(ui.canvas.editor.deck.slides[1]!.notes).toBe("");
  ui.closeReview();
  expect(root.querySelector<HTMLElement>(".pg-slide-actions")!.inert).toBe(false);
  menuButton("スライドを追加").click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(3);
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
  expect(checkboxes().every((box) => box.disabled)).toBe(true);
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
  expect(document.querySelectorAll(".pg-review-choice .pg-review-muted").length).toBe(0);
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

// @vitest-environment happy-dom

// The AI tab's proposal list: what each kind of item shows, what its buttons do, and the badge on the tab.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { createProposalSession, proposalListInput } from "@ptica/llm-tools";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "../standard-editor.ts";
import type { ProposalEntry, ProposalListHandlers, ProposalListItem } from "./list-input.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

const ARRIVED = new Date(2026, 0, 2, 10, 42).getTime();

function slide(id: string, text: string) {
  return createSlide(id, [
    createTextBox(`${id}-text`, createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun(text)])])),
  ]);
}

function setup(change: (deck: ReturnType<typeof createEmptyDeck>) => void = () => {}) {
  const deck = createEmptyDeck();
  deck.slides = [slide("s1", "一枚目"), slide("s2", "二枚目"), slide("s3", "三枚目")];
  change(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const clock = { at: ARRIVED };
  const proposals = createProposalSession({ now: () => clock.at });
  ui = new StandardEditor(root, { deck, createEditor: proposals.createEditor });
  return { clock, proposals };
}

type Session = ReturnType<typeof createProposalSession>;

function propose(proposals: Session, input: Record<string, unknown>): string {
  proposals.tools.execute("read_deck", {});
  const result = proposals.tools.execute("propose_edits", { baseVersion: ui.canvas.editor.version, ...input });
  expect(result.isError, result.content).toBe(false);
  return proposals.tools.pending().at(-1)!.id;
}

function handlers() {
  const reviewed: string[] = [];
  const accepted: string[] = [];
  const rejected: string[][] = [];
  const list: ProposalListHandlers = {
    review: (id) => reviewed.push(id),
    accept: (id) => accepted.push(id),
    reject: (ids) => rejected.push([...ids]),
  };
  return { list, reviewed, accepted, rejected };
}

function show(proposals: Session, options: Parameters<StandardEditor["showProposals"]>[2] = {}) {
  const parts = handlers();
  ui.showProposals(proposalListInput(proposals.tools), parts.list, options);
  return parts;
}

const notes = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const text = (selector: string) => document.querySelector<HTMLElement>(selector)?.textContent ?? "";
const cards = () => [...document.querySelectorAll<HTMLElement>(".pg-proposal-card")];
const chips = (card: HTMLElement) => [...card.querySelectorAll(".pg-pill")].map((pill) => pill.textContent);
const press = (within: Element, label: string) =>
  [...within.querySelectorAll<HTMLButtonElement>("button")].find((button) => button.textContent === label)!.click();
const aiTab = () => [...document.querySelectorAll<HTMLButtonElement>(".pg-tab")].find((tab) => tab.textContent?.startsWith("AI"))!;

it("says that nothing is waiting, with the host's own note under it", () => {
  const { proposals } = setup();
  show(proposals, { emptyHint: "AI に依頼すると、ここに届き、すぐに確認画面が開きます。" });
  expect(text(".pg-proposal-heading")).toBe("提案");
  expect(text(".pg-proposal-empty")).toBe("確認待ちの提案はありません。AI に依頼すると、ここに届き、すぐに確認画面が開きます。");
  expect(aiTab().querySelector(".pg-tab-count")).toBeNull();
  // The list sits at the end of the AI tab, below whatever the host put there.
  expect(ui.aside.lastElementChild?.className).toBe("pg-proposal-list");
});

it("shows a proposal with its request, the time it arrived and the places it changes", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "売上と施策のスライドを整える",
    request: "売上と重点施策のスライドを、伝わりやすく直して",
    edits: [notes("s2", "二枚目のノート"), notes("s3", "三枚目のノート"), { type: "setTheme", colors: { accent1: "1F6FEB" } }],
  });
  const { reviewed, rejected } = show(proposals);
  const [card] = cards();
  expect(card!.dataset.proposal).toBe(id);
  expect(card!.querySelector(".pg-proposal-title")?.textContent).toBe("売上と施策のスライドを整える");
  expect(card!.querySelector(".pg-proposal-time")?.textContent).toBe("10:42");
  expect(card!.querySelector(".pg-proposal-request")?.textContent).toBe("「売上と重点施策のスライドを、伝わりやすく直して」");
  expect(chips(card!)).toEqual(["スライド2", "スライド3", "テーマ"]);
  expect([...card!.querySelectorAll(".pg-proposal-actions button")].map((b) => b.textContent)).toEqual(["確認", "差し戻す"]);
  press(card!, "確認");
  expect(reviewed).toEqual([id]);
  press(card!, "差し戻す");
  expect(rejected).toEqual([[id]]);
  expect(text(".pg-proposal-heading")).toBe("確認待ち1");
  expect(aiTab().querySelector(".pg-tab-count")?.textContent).toBe("1");
});

it("marks a proposal the person has not looked at yet", () => {
  const { proposals } = setup();
  const id = propose(proposals, { label: "新しい提案", edits: [notes("s1", "ノート")] });
  show(proposals, { unseen: [id] });
  const [card] = cards();
  expect(card!.hasAttribute("data-new")).toBe(true);
  expect(chips(card!)).toContain("新着");
});

it("shows a small change in full on its card and applies it from there", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "サブタイトルを具体的にする",
    edits: [{ type: "setPlainText", elementId: "s1-text", text: "2026年4月 経営会議 資料" }],
  });
  const { accepted, reviewed } = show(proposals);
  const [card] = cards();
  const row = card!.querySelector(".pg-proposal-row")!;
  expect(row.textContent).toContain("スライド1 · テキストの文字");
  expect(row.querySelector("s")?.textContent).toBe("一枚目");
  expect(row.querySelector("b")?.textContent).toBe("2026年4月 経営会議 資料");
  expect([...card!.querySelectorAll(".pg-proposal-actions button")].map((b) => b.textContent)).toEqual(["反映", "詳しく確認", "差し戻す"]);
  press(card!, "反映");
  expect(accepted).toEqual([id]);
  press(card!, "詳しく確認");
  expect(reviewed).toEqual([id]);
});

it("leaves a change too large for a card to the review", () => {
  const { proposals } = setup();
  propose(proposals, {
    label: "一枚を作り直す",
    edits: [
      { type: "setPlainText", elementId: "s1-text", text: "新しい見出し" },
      { type: "addTextBox", slideId: "s1", id: "s1-extra", rect: { x: 10, y: 60, width: 40, height: 15 }, text: "足した文" },
    ],
  });
  show(proposals);
  expect(document.querySelector(".pg-proposal-rows")).toBeNull();
  expect([...cards()[0]!.querySelectorAll(".pg-proposal-actions button")].map((b) => b.textContent)).toEqual(["確認", "差し戻す"]);
});

it("shows on a small card every change it applies, the slide's own settings included", () => {
  const { proposals } = setup();
  propose(proposals, {
    label: "直して隠す",
    edits: [
      { type: "setPlainText", elementId: "s1-text", text: "新しい" },
      { type: "setSlideProps", slideId: "s1", props: { hidden: true } },
    ],
  });
  show(proposals);
  const rows = [...cards()[0]!.querySelectorAll(".pg-proposal-row")].map((row) => row.textContent);
  expect(rows).toEqual([expect.stringContaining("スライドの表示"), expect.stringContaining("テキストの文字")]);
});

it("counts the values a change sets, not its lines, before it offers a small card", () => {
  const { proposals } = setup();
  propose(proposals, {
    label: "動かして名前も変える",
    edits: [
      { type: "setPlainText", elementId: "s1-text", text: "新しい" },
      { type: "setElementProps", elementId: "s1-text", props: { frame: createFrame(500000, 500000, 3000000, 600000), name: "見出し" } },
      { type: "setSlideProps", slideId: "s1", props: { hidden: true } },
    ],
  });
  show(proposals);
  expect(document.querySelector(".pg-proposal-rows")).toBeNull();
  expect([...cards()[0]!.querySelectorAll(".pg-proposal-actions button")].map((b) => b.textContent)).toEqual(["確認", "差し戻す"]);
});

it("counts each value a format change sets, so a text change that also restyles the text is left to the review", () => {
  const { proposals } = setup();
  propose(proposals, {
    label: "目立たせる",
    edits: [
      { type: "setPlainText", elementId: "s1-text", text: "新しい" },
      { type: "setTextStyle", target: { elementId: "s1-text" }, style: { color: "FF0000", bold: true, fontSize: 60 } },
    ],
  });
  show(proposals);
  expect(document.querySelector(".pg-proposal-rows")).toBeNull();
  expect([...cards()[0]!.querySelectorAll(".pg-proposal-actions button")].map((b) => b.textContent)).toEqual(["確認", "差し戻す"]);
});

it("shows a change of the text's color on the card with the color before and after", () => {
  const { proposals } = setup();
  const id = propose(proposals, {
    label: "赤くする",
    edits: [{ type: "setTextStyle", target: { elementId: "s1-text" }, style: { color: "FF0000" } }],
  });
  const { accepted } = show(proposals);
  const rows = [...cards()[0]!.querySelectorAll(".pg-proposal-row")];
  expect(rows.map((row) => row.textContent)).toEqual(["スライド1 · テキストの文字色濃色 1 → #FF0000"]);
  press(cards()[0]!, "反映");
  expect(accepted).toEqual([id]);
});

it("leaves to the review a change whose values a card cannot show before and after", () => {
  const { proposals } = setup();
  propose(proposals, {
    label: "動かす",
    edits: [{ type: "setElementProps", elementId: "s1-text", props: { frame: createFrame(500000, 500000, 3000000, 600000) } }],
  });
  show(proposals);
  expect(document.querySelector(".pg-proposal-rows")).toBeNull();
  expect([...cards()[0]!.querySelectorAll(".pg-proposal-actions button")].map((b) => b.textContent)).toEqual(["確認", "差し戻す"]);
});

it("shows on the card a change of the stacking order next to a change of text", () => {
  const { proposals } = setup((deck) =>
    deck.slides[0]!.elements.push(
      createTextBox("s1-box", createFrame(0, 700000, 3000000, 600000), createTextBody([createParagraph([createTextRun("箱")])])),
    ),
  );
  propose(proposals, {
    label: "前に出す",
    edits: [
      { type: "setPlainText", elementId: "s1-box", text: "新しい箱" },
      { type: "reorderElements", elementIds: ["s1-text"], order: "front" },
    ],
  });
  show(proposals);
  const rows = [...cards()[0]!.querySelectorAll(".pg-proposal-row")].map((row) => row.textContent);
  expect(rows).toEqual(["スライド1 · テキストの文字箱 → 新しい箱", "スライド1 · テキストの重なり順最背面 → 最前面"]);
});

it("ties the continuations together and opens the chain up to the step the person picks", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "スライドを追加", request: "最後にスライドを足して", edits: [notes("s1", "一")] });
  const next = propose(proposals, { label: "施策を3つ並べる", after: base, edits: [notes("s2", "二")] });
  const { reviewed, rejected } = show(proposals);
  const group = document.querySelector<HTMLElement>(".pg-proposal-group")!;
  expect(group.querySelector(".pg-proposal-group-title")?.textContent).toBe("続きの提案 · 2件");
  expect([...group.querySelectorAll(".pg-proposal-step-title")].map((step) => step.textContent)).toEqual([
    "スライドを追加",
    "施策を3つ並べる",
  ]);
  press(group, "1 だけを確認");
  expect(reviewed).toEqual([base]);
  press(group, "確認");
  expect(reviewed).toEqual([base, next]);
  press(group, "差し戻す");
  expect(rejected).toEqual([[base, next]]);
});

it("groups the proposals that change the same content and compares them side by side", () => {
  const { proposals } = setup();
  const first = propose(proposals, { label: "表紙のタイトルを短くする", edits: [notes("s1", "短く")] });
  propose(proposals, { label: "タイトルを強調色にする", edits: [notes("s1", "強調")] });
  const { reviewed } = show(proposals);
  const group = document.querySelector<HTMLElement>(".pg-proposal-group-warn")!;
  expect(group.querySelector(".pg-proposal-group-title")?.textContent).toBe("同じ箇所を変える提案 · 2件");
  expect(group.querySelector(".pg-proposal-warn")?.textContent).toBe("どちらかを反映すると、もう片方は作り直しが必要になります。");
  expect([...group.querySelectorAll("li")].map((name) => name.textContent)).toEqual(["表紙のタイトルを短くする", "タイトルを強調色にする"]);
  press(group, "並べて比べる");
  expect(reviewed).toEqual([first]);
});

it("moves a proposal the document left behind to its own section, and closes its card on request", () => {
  const { proposals } = setup();
  const mine = propose(proposals, { label: "グラフの数値を更新する", edits: [notes("s1", "数値")] });
  const other = propose(proposals, { label: "タイトルを強調色にする", edits: [notes("s1", "強調")] });
  expect(proposals.tools.accept(other)).toEqual({ ok: true });
  show(proposals);
  const [stale] = document.querySelectorAll<HTMLElement>(".pg-proposal-stale");
  expect(stale!.dataset.proposal).toBe(mine);
  expect(stale!.querySelector(".pg-proposal-muted")?.textContent).toBe(
    "「タイトルを強調色にする」を反映したため、今の文書には反映できません。理由は AI に伝わっています。",
  );
  expect([...document.querySelectorAll(".pg-proposal-heading")].map((h) => h.textContent)).toEqual(["確認待ち0", "作り直しが必要1"]);
  press(stale!, "閉じる");
  expect(document.querySelector(".pg-proposal-stale")).toBeNull();
  // The AI still has the reason, so the tab counts nothing new.
  expect(aiTab().querySelector(".pg-tab-count")).toBeNull();
});

it("names the slide the person edited under a proposal that no longer applies", () => {
  const { proposals } = setup();
  propose(proposals, { label: "グラフの数値を更新する", edits: [{ type: "setPlainText", elementId: "s2-text", text: "新しい数値" }] });
  ui.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "s2-text" }] });
  show(proposals);
  expect(text(".pg-proposal-stale .pg-proposal-muted")).toBe(
    "あなたがスライド2を編集したため、今の文書には反映できません。理由は AI に伝わっています。",
  );
});

it("says what became of the proposal a continuation built on", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "スライドを追加", edits: [notes("s1", "一")] });
  propose(proposals, { label: "施策を3つ並べる", after: base, edits: [notes("s2", "二")] });
  propose(proposals, { label: "スライドを追加", proposalId: base, edits: [notes("s1", "改")] });
  show(proposals);
  expect(text(".pg-proposal-stale .pg-proposal-muted")).toBe(
    "土台の提案「スライドを追加」が改訂されたため、今の文書には反映できません。理由は AI に伝わっています。",
  );
});

it("tells a continuation the agent withdrew with its base from one the person sent back", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "スライドを追加", edits: [notes("s1", "一")] });
  propose(proposals, { label: "施策を3つ並べる", after: base, edits: [notes("s2", "二")] });
  proposals.tools.execute("withdraw_proposal", { proposalId: base, reason: "依頼が変わったため" });
  show(proposals);
  document.querySelector<HTMLButtonElement>(".pg-proposal-history-toggle")!.click();
  const rows = [...document.querySelectorAll<HTMLElement>(".pg-proposal-history-row")];
  expect(rows.map((row) => row.querySelector(".pg-pill")?.textContent)).toEqual(["取り下げ", "取り下げ"]);
  expect(rows.map((row) => row.querySelector(".pg-proposal-muted")?.textContent)).toEqual([
    "AI が土台の提案と一緒に取り下げました",
    "AI: 依頼が変わったため",
  ]);
});

it("tells a proposal the agent withdrew once it needed a rebuild from a plain withdrawal", () => {
  const { proposals } = setup();
  const stale = propose(proposals, {
    label: "グラフの数値を更新する",
    edits: [{ type: "setPlainText", elementId: "s2-text", text: "新しい数値" }],
  });
  ui.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "s2-text" }] });
  proposals.tools.execute("withdraw_proposal", { proposalId: stale, reason: "あなたの編集を生かして作り直すため" });
  show(proposals);
  document.querySelector<HTMLButtonElement>(".pg-proposal-history-toggle")!.click();
  expect(text(".pg-proposal-history-row .pg-proposal-muted")).toBe("作り直しが必要になったあと、AI: あなたの編集を生かして作り直すため");
});

it("shows each proposal once even when a host lists two continuations of one base", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "土台", edits: [notes("s1", "一")] });
  propose(proposals, { label: "続き", after: base, edits: [notes("s2", "二")] });
  // The tools keep a chain linear, so a list with a second continuation of the same base is one a host built itself.
  const steps = (proposalListInput(proposals.tools).items[0] as { steps: readonly ProposalEntry[] }).steps;
  const other: ProposalEntry = { ...steps[1]!, id: "p9", title: "別の続き" };
  const { list, reviewed, rejected } = handlers();
  const items: ProposalListItem[] = [
    { kind: "chain", at: 0, steps },
    { kind: "chain", at: 1, steps: [steps[0]!, other] },
  ];
  ui.showProposals({ items, rebuild: [], history: [] }, list);
  const titles = [...document.querySelectorAll(".pg-proposal-step-title, .pg-proposal-card .pg-proposal-title")];
  expect(titles.map((title) => title.textContent)).toEqual(["土台", "続き", "別の続き"]);
  const card = document.querySelector<HTMLElement>(".pg-proposal-card")!;
  expect(card.querySelector(".pg-proposal-muted")?.textContent).toBe("「土台」の上に作成");
  press(card, "確認");
  press(card, "差し戻す");
  expect(reviewed).toEqual(["p9"]);
  expect(rejected).toEqual([["p9"]]);
  expect(aiTab().querySelector(".pg-tab-count")?.textContent).toBe("2");
});

it("keeps the history closed until the person opens it, and says how each proposal ended", () => {
  const { proposals } = setup();
  const partial = propose(proposals, { label: "売上と施策のスライドを整える", edits: [notes("s1", "一"), notes("s2", "二")] });
  expect(proposals.tools.accept(partial, { units: ["slide:s1"] })).toEqual({ ok: true });
  const sent = propose(proposals, { label: "表紙の写真を差し替える", edits: [notes("s3", "写真")] });
  proposals.tools.reject(sent, { comment: "写真は今のままにして" });
  show(proposals);
  const toggle = document.querySelector<HTMLButtonElement>(".pg-proposal-history-toggle")!;
  expect(toggle.textContent).toBe("終わった提案（2）");
  expect(toggle.getAttribute("aria-expanded")).toBe("false");
  expect(document.querySelector(".pg-proposal-history")).toBeNull();
  toggle.click();
  const rows = [...document.querySelectorAll<HTMLElement>(".pg-proposal-history-row")];
  expect(rows.map((row) => row.querySelector(".pg-pill")?.textContent)).toEqual(["差し戻し", "一部反映"]);
  expect(rows[0]!.textContent).toContain("コメント: 写真は今のままにして");
  expect(rows[1]!.textContent).toContain("スライド1を反映。スライド2は見送り");
});

it("counts only the proposals that wait for a decision on the AI tab", () => {
  const { proposals } = setup();
  const base = propose(proposals, { label: "一つ目", edits: [notes("s1", "一")] });
  propose(proposals, { label: "続き", after: base, edits: [notes("s2", "二")] });
  propose(proposals, { label: "別の場所", edits: [notes("s3", "三")] });
  show(proposals);
  // The chain is one decision, so the badge counts it once.
  expect(aiTab().querySelector(".pg-tab-count")?.textContent).toBe("2");
  expect(aiTab().querySelector(".pg-tab-count")?.getAttribute("aria-label")).toBe("確認待ち 2 件");
});

it("keeps the proposals the host already put in the tab above the list", () => {
  const { proposals } = setup();
  const host = document.createElement("section");
  host.className = "host-content";
  ui.aside.append(host);
  propose(proposals, { label: "届いた提案", edits: [notes("s1", "ノート")] });
  show(proposals);
  show(proposals);
  expect([...ui.aside.children].map((child) => child.className)).toEqual(["host-content", "pg-proposal-list"]);
});

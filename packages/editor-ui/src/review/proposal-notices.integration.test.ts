// @vitest-environment happy-dom

// What the editor says once a decision ends (T1–T5): one notice for everything one action closed, in the words of
// the editor, and never a notice about the list over a review the person is reading.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { createProposalSession, type ProposalDecision, proposalListInput, reviewInput } from "@ptica/llm-tools";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "../standard-editor.ts";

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

function setup() {
  const deck = createEmptyDeck();
  deck.slides = [slide("s1", "一枚目"), slide("s2", "二枚目"), slide("s3", "三枚目")];
  const root = document.createElement("div");
  document.body.append(root);
  const proposals = createProposalSession({});
  ui = new StandardEditor(root, { deck, createEditor: proposals.createEditor });
  // What each action closed, as a host collects it from the session's events.
  let closed: string[] = [];
  proposals.subscribe((event) => {
    if (event.kind === "closed") closed.push(event.id);
  });
  const act = (run: () => void): ProposalDecision[] => {
    closed = [];
    run();
    const { history } = proposalListInput(proposals.tools);
    return closed.flatMap((id) => history.filter((decision) => decision.id === id));
  };
  return { proposals, act };
}

type Session = ReturnType<typeof createProposalSession>;

function propose(proposals: Session, input: Record<string, unknown>): string {
  proposals.tools.execute("read_deck", {});
  const result = proposals.tools.execute("propose_edits", { baseVersion: ui.canvas.editor.version, ...input });
  expect(result.isError, result.content).toBe(false);
  return proposals.tools.pending().at(-1)!.id;
}

const notes = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const chainOrder = (decisions: ProposalDecision[], order: string[]) =>
  [...decisions].sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
const handlers = { accept: () => ({ ok: true }), reject: () => ({ ok: true }), later: () => {} };

it("says once what a chain applied, and names only the other proposals it left needing a rebuild", () => {
  const { proposals, act } = setup();
  const base = propose(proposals, { label: "土台", edits: [notes("s1", "一")] });
  const next = propose(proposals, { label: "続き", after: base, edits: [notes("s2", "二")] });
  propose(proposals, { label: "別の依頼", edits: [notes("s2", "別")] });
  const decisions = act(() => proposals.accept(next));
  expect(decisions.map((decision) => decision.result)).toEqual(["accepted", "accepted"]);
  ui.notifyDecision(chainOrder(decisions, [base, next]), { rebuild: proposalListInput(proposals.tools).rebuild, undo: () => {} });
  expect(ui.notice?.text).toBe("「土台」、「続き」を反映しました。「別の依頼」は作り直しが必要になりました。");
});

it("names every proposal one decision sent back, the continuations that went with it included", () => {
  const { proposals, act } = setup();
  const base = propose(proposals, { label: "土台", edits: [notes("s1", "一")] });
  propose(proposals, { label: "続き", after: base, edits: [notes("s2", "二")] });
  ui.notifyDecision(
    act(() => proposals.reject(base, { comment: "要らない" })),
    {},
  );
  expect(ui.notice?.text).toBe("「土台」、「続き」を差し戻しました。コメントは AI に届きます。");
});

it("says nothing of its own for a continuation the agent withdrew with its base", () => {
  const { proposals, act } = setup();
  const base = propose(proposals, { label: "土台", edits: [notes("s1", "一")] });
  propose(proposals, { label: "続き", after: base, edits: [notes("s2", "二")] });
  const decisions = act(() => proposals.tools.execute("withdraw_proposal", { proposalId: base, reason: "依頼が変わったため" }));
  ui.notifyDecision(decisions.slice(0, 1), {});
  expect(ui.notice?.text).toBe("AI が「土台」を取り下げました（依頼が変わったため）。");
  ui.dismissNotice();
  ui.notifyDecision(decisions.slice(1), {});
  expect(decisions[1]?.result).toBe("base-withdrawn");
  expect(ui.notice).toBeUndefined();
});

it("names the slides a partial accept applied or left out, also those the document does not have", () => {
  const { proposals, act } = setup();
  const id = propose(proposals, {
    label: "整える",
    edits: [notes("s1", "一"), { type: "addSlide", id: "n1" }, { type: "deleteSlide", slideId: "s3" }],
  });
  const keys = proposals.tools.proposalUnits(id).map((unit) => unit.key);
  const added = keys.find((key) => key.includes("n1"))!;
  ui.notifyDecision(
    act(() => proposals.accept(id, { units: keys.filter((key) => key !== added) })),
    {},
  );
  expect(ui.notice?.text).toBe("「整える」を反映しました（スライド1、スライドの削除）。");
  ui.showProposals(proposalListInput(proposals.tools), { review() {}, accept() {}, reject() {} });
  document.querySelector<HTMLButtonElement>(".pg-proposal-history-toggle")!.click();
  expect(document.querySelector(".pg-proposal-history-row")?.textContent).toContain(
    "スライド1、スライドの削除を反映。スライドの追加は見送り",
  );
});

it("keeps a withdrawal and the count of waiting proposals off a review, and takes them away when one opens", () => {
  const { proposals, act } = setup();
  const reviewed = propose(proposals, { label: "確認中", edits: [notes("s1", "一")] });
  const waiting = propose(proposals, { label: "待っている", edits: [notes("s2", "二")] });
  ui.openReview(reviewInput(proposals.tools, reviewed)!, handlers);
  ui.notifyDecision(
    act(() => proposals.tools.execute("withdraw_proposal", { proposalId: waiting })),
    {},
  );
  ui.notifyWaiting(1, () => {});
  expect(ui.notice).toBeUndefined();
  ui.closeReview();
  ui.notifyWaiting(1, () => {});
  expect(ui.notice?.text).toBe("確認待ちの提案が 1 件あります。");
  ui.openReview(reviewInput(proposals.tools, reviewed)!, handlers);
  expect(ui.notice).toBeUndefined();
  // What a decision did stays over the next review, so that its 元に戻す can still be pressed (decision 2).
  ui.closeReview();
  const other = propose(proposals, { label: "次", edits: [notes("s3", "三")] });
  ui.notifyDecision(
    act(() => proposals.accept(reviewed)),
    { undo: () => {} },
  );
  ui.openReview(reviewInput(proposals.tools, other)!, handlers);
  expect(ui.notice?.text).toBe("「確認中」を反映しました。");
});

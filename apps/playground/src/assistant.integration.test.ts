// @vitest-environment happy-dom
// Checks the tool use loop and how proposals are reviewed and applied, with scripted replies in place of the LLM.
// server/*.test.ts checks the conversion for each API (src/server/).

import { locateElement } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { runAssistant, type SendTurn } from "./assistant.ts";
import { AssistantPanel } from "./assistant-panel.ts";
import { createPlayground, type Playground } from "./playground.ts";
import type { Turn, TurnRequest } from "./server/types.ts";

type Reply = Omit<Turn, "history">;

/** Returns the given replies in turn and records the requests. The history gains each input and a mark for the reply. */
function scripted(...replies: ((request: TurnRequest) => Reply)[]): SendTurn & { requests: TurnRequest[] } {
  const requests: TurnRequest[] = [];
  const send: SendTurn = async (request) => {
    requests.push(structuredClone(request));
    const reply = replies.shift()!(request);
    return { ...reply, history: [...request.history, request.input, "assistant"] };
  };
  return Object.assign(send, { requests });
}

const call = (id: string, name: string, input: unknown): Reply => ({ texts: [], toolCalls: [{ id, name, input }], stop: "tool_use" });

let pg: Playground;

beforeEach(() => {
  document.body.replaceChildren();
  const root = document.createElement("div");
  document.body.append(root);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [createTextBox("title", createFrame(0, 0, 1000, 500), createTextBody([createParagraph([createTextRun("古い")])]))]),
  );
  pg = createPlayground(root, { deck, width: 960 });
});

const titleText = () =>
  ((locateElement(pg.canvas.editor.deck, "title")!.element as ShapeElement).text!.paragraphs[0]!.inlines[0] as { text: string }).text;

const toolResults = (request: TurnRequest) => {
  if (request.input.kind !== "toolResults") throw new Error("The input is not a tool result.");
  return request.input.results;
};

describe("runAssistant", () => {
  it("runs read and propose tools against the editor, and leaves the document unchanged until accepted", async () => {
    const send = scripted(
      () => ({ ...call("t1", "read_deck", {}), texts: ["読みます"] }),
      (request) => {
        const version = toolValue(toolResults(request)[0]!).version;
        const edits = [{ type: "setPlainText", elementId: "title", text: "新しい" }];
        return call("t2", "propose_edits", { baseVersion: version, label: "変更", edits });
      },
      () => ({ texts: ["提案しました"], toolCalls: [], stop: "end" }),
    );
    const events: string[] = [];
    const history = await runAssistant("タイトルを変えて", [], pg.proposals.tools, send, (e) =>
      events.push(e.kind === "text" ? e.text : e.kind),
    );

    expect(events).toEqual(["読みます", "tool", "tool", "提案しました"]);
    expect(send.requests[0]!.input).toEqual({ kind: "user", text: "タイトルを変えて" });
    expect(send.requests[1]!.tools.map((t) => t.name)).toEqual([
      "read_deck",
      "propose_edits",
      "withdraw_proposal",
      "get_edit_schema",
      "get_extensions",
      "propose_extension",
    ]);
    expect(toolResults(send.requests[1]!)[0]).toMatchObject({ id: "t1", isError: false });
    // The history the development server returned goes to the next request as it is.
    expect(send.requests[2]!.history).toEqual(send.requests[1]!.history.concat([send.requests[1]!.input, "assistant"]));
    expect(history).toHaveLength(6);
    expect(titleText()).toBe("古い");
    expect(pg.proposals.tools.pending().map((p) => p.id)).toEqual(["p1"]);

    pg.proposals.accept("p1");
    expect(titleText()).toBe("新しい");
    expect(pg.proposals.tools.pending()).toEqual([]);
  });

  it("returns tool errors to the model and stops on refusals", async () => {
    const send = scripted(
      () => call("t1", "propose_edits", { baseVersion: 0, label: "x", edits: [] }),
      () => ({ texts: [], toolCalls: [], stop: "refusal" }),
    );
    const events: string[] = [];
    await runAssistant("x", [], pg.proposals.tools, send, (e) => events.push(e.kind));
    expect(toolResults(send.requests[1]!)[0]!.isError).toBe(true);
    expect(events).toEqual(["tool", "error"]);
  });
});

describe("proposal review", () => {
  function propose() {
    pg.proposals.tools.execute("read_deck", {});
    const r = pg.proposals.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "変更",
      edits: [{ type: "setPlainText", elementId: "title", text: "新しい" }],
    });
    expect(r.isError, r.content).toBe(false);
  }
  const cards = () => [...document.querySelectorAll<HTMLElement>(".pg-proposal-card")];
  const press = (within: Element, label: string) =>
    [...within.querySelectorAll<HTMLButtonElement>("button")].find((button) => button.textContent === label)!.click();

  it("opens the review of a proposal that arrives, with the changed elements outlined", () => {
    new AssistantPanel(pg, scripted());
    propose();
    expect(pg.reviewId).toBe("p1");
    const figures = [...document.querySelectorAll(".pg-review-figure")];
    expect(figures.map((figure) => figure.querySelector(".cx-run")?.textContent)).toEqual(["古い", "新しい"]);
    expect(document.querySelectorAll(".pg-review-changed")).toHaveLength(1);
    // Escape closes the review as あとで確認 does: the document stays and the notice counts what waits (T4).
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(pg.reviewId).toBeUndefined();
    expect(titleText()).toBe("古い");
    expect(pg.proposals.tools.pending()).toHaveLength(1);
    expect(pg.notice?.text).toBe("確認待ちの提案が 1 件あります。");
  });

  it("applies the proposal from the review, closes it and says what it applied", () => {
    new AssistantPanel(pg, scripted());
    propose();
    document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "ありがとう";
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(titleText()).toBe("新しい");
    expect(pg.reviewId).toBeUndefined();
    expect(pg.proposals.tools.proposalStatus("p1")).toMatchObject({ status: "accepted", comment: "ありがとう" });
    expect(pg.notice?.text).toBe("「変更」を反映しました。");
    // 元に戻す takes back the same step as Ctrl+Z (T1).
    press(document.querySelector(".pg-notice")!, "元に戻す");
    expect(titleText()).toBe("古い");
  });

  it("opens the next proposal once the user decides on the one they are reviewing", () => {
    new AssistantPanel(pg, scripted());
    propose();
    // Another request's proposal changes something else. It does not overlap, so it opens after this review.
    pg.proposals.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "もう一つ",
      edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "メモ" }],
    });
    expect(pg.reviewId).toBe("p1");
    expect(document.querySelector(".pg-review-notice")?.textContent).toContain("ほかに 1 件");
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(pg.reviewId).toBe("p2");
  });

  it("shows the list instead of the review when the person asks to see what else arrived", () => {
    new AssistantPanel(pg, scripted());
    propose();
    pg.proposals.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "もう一つ",
      edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "メモ" }],
    });
    press(document.querySelector(".pg-review-banner")!, "一覧を見る");
    expect(pg.reviewId).toBeUndefined();
    expect(cards().map((card) => card.dataset.proposal)).toEqual(["p1", "p2"]);
  });

  it("sends a proposal back from its card, without a comment", () => {
    new AssistantPanel(pg, scripted());
    propose();
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    press(cards()[0]!, "差し戻す");
    expect(pg.proposals.tools.pending()).toEqual([]);
    expect(titleText()).toBe("古い");
    expect(document.querySelector(".pg-proposal-empty")?.textContent).toContain("ありません");
    expect(pg.notice?.text).toBe("「変更」を差し戻しました。");
  });

  it("opens the review even while the person is editing text, since they asked the AI themselves", () => {
    new AssistantPanel(pg, scripted());
    pg.canvas.startEditing("title");
    propose();
    expect(pg.reviewId).toBe("p1");
    expect(pg.canvas.state.mode.kind).not.toBe("text");
  });

  it("marks a proposal that waited behind a review as new until the person opens it", () => {
    new AssistantPanel(pg, scripted());
    propose();
    pg.proposals.tools.execute("propose_edits", {
      baseVersion: 0,
      label: "もう一つ",
      edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "メモ" }],
    });
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(cards().map((card) => card.hasAttribute("data-new"))).toEqual([false, true]);
    expect(cards()[1]?.textContent).toContain("新着");
    // A proposal that changes one line of the notes shows in full on its card, so its review opens from 詳しく確認 (L7).
    press(cards()[1]!, "詳しく確認");
    expect(pg.reviewId).toBe("p2");
    expect(cards()[1]?.hasAttribute("data-new")).toBe(false);
  });

  it("opens the review of the proposal that a request from the prompt produces", async () => {
    const edit = { baseVersion: 0, label: "変更", edits: [{ type: "setPlainText", elementId: "title", text: "新しい" }] };
    const panel = new AssistantPanel(
      pg,
      scripted(
        () => call("t1", "read_deck", {}),
        () => call("t2", "propose_edits", edit),
        () => ({ texts: ["提案しました"], toolCalls: [], stop: "end" }),
      ),
    );
    const prompt = document.querySelector<HTMLTextAreaElement>(".pg-prompt")!;
    prompt.focus();
    prompt.value = "タイトルを変えて";
    await panel.ask();
    expect(pg.reviewId).toBe("p1");
    expect(cards()[0]?.hasAttribute("data-new")).toBe(false);
  });

  it("keeps the proposals that arrive while a review is open waiting in the list", async () => {
    const panel = new AssistantPanel(
      pg,
      scripted(
        () => {
          propose();
          expect(pg.reviewId).toBe("p1");
          document.querySelector<HTMLTextAreaElement>(".pg-json")!.value = JSON.stringify({
            baseVersion: 0,
            label: "手で書いた提案",
            edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "メモ" }],
          });
          panel.proposeJson();
          return call("own", "propose_edits", {
            baseVersion: 0,
            label: "依頼",
            edits: [{ type: "addSlide", id: "s2" }],
          });
        },
        () => ({ texts: [], toolCalls: [], stop: "end" }),
      ),
    );
    document.querySelector<HTMLTextAreaElement>(".pg-prompt")!.value = "依頼";
    await panel.ask();
    // The review of the first proposal stays open, and the two that arrived later wait in the list.
    expect(pg.reviewId).toBe("p1");
    expect(document.querySelector(".pg-review-banner")?.textContent).toContain("ほかに 2 件");
  });

  it("does not rebase the pending proposals or rebuild their list when only the view changes", () => {
    new AssistantPanel(pg, scripted());
    for (const text of ["一", "二", "三"])
      pg.proposals.tools.execute("propose_edits", {
        baseVersion: 0,
        label: text,
        edits: [{ type: "setPlainText", elementId: "title", text }],
      });
    pg.closeReview();
    pg.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "メモ" } }] });
    const group = document.querySelector(".pg-proposal-group");
    const rebase = vi.spyOn(pg.canvas.editor, "propose");
    pg.canvas.select(["title"]);
    pg.canvas.select([]);
    pg.canvas.view.setZoom(1.5);
    expect(rebase).not.toHaveBeenCalled();
    expect(document.querySelector(".pg-proposal-group")).toBe(group);
  });

  it("moves a proposal the person's own edit left behind to 作り直しが必要", () => {
    new AssistantPanel(pg, scripted());
    propose();
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    // The person edits the same text after the proposal was made.
    pg.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "title" }] });
    const stale = document.querySelector<HTMLElement>(".pg-proposal-stale")!;
    expect(stale.dataset.proposal).toBe("p1");
    expect(stale.textContent).toContain("今の文書には反映できません");
    expect([...stale.querySelectorAll("button")].map((button) => button.textContent)).toEqual(["閉じる"]);
    expect(pg.reviewId).toBeUndefined();
  });
});

describe("decisions on a review", () => {
  /** The proposal the agent sends, on the document as it is now. */
  function send(label: string, edits: unknown[], extra: Record<string, unknown> = {}): string {
    pg.proposals.tools.execute("read_deck", {});
    const r = pg.proposals.tools.execute("propose_edits", { baseVersion: pg.canvas.editor.version, label, edits, ...extra });
    expect(r.isError, r.content).toBe(false);
    return pg.proposals.tools.pending().at(-1)!.id;
  }
  const title = (text: string) => ({ type: "setPlainText", elementId: "title", text });
  const notes = (text: string) => ({ type: "setSpeakerNotes", slideId: "s1", text });
  const press = (within: Element, label: string) =>
    [...within.querySelectorAll<HTMLButtonElement>("button")].find((button) => button.textContent === label)!.click();
  const panel = () => document.querySelector<HTMLElement>(".pg-review-panel, .ptica-editor")!;
  const banners = () => [...document.querySelectorAll(".pg-review-banner")].map((banner) => banner.textContent);
  const choose = (index: number) => {
    const radio = document.querySelectorAll<HTMLInputElement>('.pg-review-choice input[type="radio"]')[index]!;
    radio.checked = true;
    radio.dispatchEvent(new Event("change"));
  };
  /** Every review the panel opens, by the proposal it opens on. */
  function opened(): (string | undefined)[] {
    const ids: (string | undefined)[] = [];
    const open = pg.openReview.bind(pg);
    vi.spyOn(pg, "openReview").mockImplementation((input, handlers, options) => {
      ids.push(input.id);
      open(input, handlers, options);
    });
    return ids;
  }
  /** Two proposals of different requests on the title, and one more on the notes that waits behind them. */
  function comparison() {
    new AssistantPanel(pg, scripted());
    const a = send("短くする", [title("A")], { request: "短く" });
    const b = send("強調する", [title("B")], { request: "強調" });
    const c = send("ノート", [notes("メモ")]);
    pg.closeReview();
    press(document.querySelector(".pg-proposal-group-warn")!, "並べて比べる");
    expect(pg.reviewId).toBe(a);
    return { a, b, c };
  }

  it("ends a comparison when the person applies its second proposal, and opens the one that waited", () => {
    const { b, c } = comparison();
    choose(1);
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(titleText()).toBe("B");
    expect(pg.proposals.tools.proposalStatus(b).status).toBe("accepted");
    expect(pg.reviewId).toBe(c);
    expect(pg.notice?.text).toBe("「強調する」を反映しました。「短くする」は作り直しが必要になりました。");
  });

  it("keeps comparing what is left when the person sends one proposal back from its column", async () => {
    const { a, b, c } = comparison();
    document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "強調のほうがいい";
    document.querySelector<HTMLButtonElement>('.pg-review-drop[aria-label="「短くする」だけを差し戻す"]')!.click();
    expect(pg.proposals.tools.proposalStatus(a).status).toBe("rejected");
    // The proposal that is left is reviewed on its own, with what the person wrote, and nothing says it was revised.
    expect(pg.reviewId).toBe(b);
    expect(document.querySelectorAll(".pg-review-drop")).toHaveLength(0);
    expect(document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value).toBe("強調のほうがいい");
    expect(banners().join("")).not.toContain("改訂");
    expect(pg.notice?.text).toBe("「短くする」を差し戻しました。");
    const accept = document.querySelector<HTMLButtonElement>(".pg-review-accept")!;
    // The review stays open for what is left, so it takes the controls back once the decision has ended.
    await vi.waitFor(() => expect(accept.disabled).toBe(false));
    accept.click();
    expect(titleText()).toBe("B");
    expect(pg.reviewId).toBe(c);
  });

  it("tells a revision of the proposal the person chose in a comparison, and applies the revision they then see", () => {
    const { a, b } = comparison();
    choose(1);
    const revision = send("強調を強める", [title("B2")], { proposalId: b, request: "強調" });
    expect(pg.reviewId).toBe(a);
    expect(banners().join("")).toContain("AI が「強調する」を改訂しました（改訂1: 強調を強める）。");
    expect(document.querySelectorAll(".pg-review-card[data-revised]")).toHaveLength(1);
    expect([...document.querySelectorAll<HTMLInputElement>('.pg-review-choice input[type="radio"]')].map((r) => r.checked)).toEqual([
      false,
      true,
    ]);
    // The revision does not wait in the list behind the review: it is on screen.
    expect(banners().join("")).not.toContain("ほかに 2 件");
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(pg.proposals.tools.proposalStatus(revision).status).toBe("accepted");
    expect(titleText()).toBe("B2");
  });

  it("swaps in a revision that arrives already unable to apply, says why and sends it back, as VS Code does", () => {
    // A change that lands between the revision and the review hearing of it, as one on its way does in VS Code. Here a
    // listener before the panel's makes it: the person's edit, past the locked review, as an undo in VS Code does.
    let revising = false;
    pg.proposals.subscribe((event) => {
      if (revising && event.kind === "proposal")
        pg.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "title" }], origin: "user" });
    });
    new AssistantPanel(pg, scripted());
    const id = send("見出し", [title("新")]);
    expect(pg.reviewId).toBe(id);
    revising = true;
    const revision = send("見出しを短く", [title("短")], { proposalId: id });
    expect(pg.proposals.tools.proposalStatus(revision).status).toBe("needs-rebuild");
    expect(pg.reviewId).toBe(revision);
    expect(banners()).toEqual([
      "あなたの編集と同じ箇所を変えていたため、今の文書には反映できません。AI に作り直しを頼むか、閉じてください。",
    ]);
    expect(document.querySelector(".pg-review-revisions-summary")?.textContent).toBe("改訂1");
    expect(document.querySelector<HTMLButtonElement>(".pg-review-accept")!.disabled).toBe(true);
    // 差し戻す sends back the revision on screen and ends the review.
    press(document.querySelector(".pg-review-panel")!, "差し戻す");
    expect(pg.proposals.tools.proposalStatus(revision).status).toBe("rejected");
    expect(pg.reviewId).toBeUndefined();
  });

  it("tells the agent's withdrawal of one proposal of a comparison and keeps comparing the rest", () => {
    const { a, b, c } = comparison();
    pg.proposals.tools.execute("withdraw_proposal", { proposalId: b, reason: "依頼が変わったため" });
    expect(pg.reviewId).toBe(a);
    expect(document.querySelectorAll(".pg-review-drop")).toHaveLength(0);
    expect(banners().join("")).toContain("AI が「強調する」を取り下げました（依頼が変わったため）。");
    expect(banners().join("")).toContain("ほかに 1 件");
    expect(pg.notice).toBeUndefined();
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(titleText()).toBe("A");
    expect(pg.reviewId).toBe(c);
  });

  it("keeps the rest of a comparison applying when the agent withdraws the proposal the review opened on", () => {
    const { a, b, c } = comparison();
    pg.proposals.tools.execute("withdraw_proposal", { proposalId: a, reason: "やめた" });
    expect(pg.reviewId).toBe(b);
    expect(banners().join("")).toContain("AI が「短くする」を取り下げました（やめた）。");
    // Only the proposal on the notes waits behind the review; the one on screen does not count.
    expect(banners().join("")).toContain("ほかに 1 件");
    const accept = document.querySelector<HTMLButtonElement>(".pg-review-accept")!;
    expect(accept.disabled).toBe(false);
    accept.click();
    expect(titleText()).toBe("B");
    expect(pg.reviewId).toBe(c);
  });

  it("tells the agent's withdrawal of a chain once, and never shows the chain as a single proposal on the way", async () => {
    new AssistantPanel(pg, scripted());
    const base = send("土台", [notes("一")]);
    send("続き", [title("続き")], { after: base });
    pg.closeReview();
    press(document.querySelector(".pg-proposal-group")!, "確認");
    const kinds: string[] = [];
    const update = pg.updateReview.bind(pg);
    vi.spyOn(pg, "updateReview").mockImplementation((input) => {
      kinds.push(input.blocked ? "blocked" : input.kind);
      update(input);
    });
    pg.proposals.tools.execute("withdraw_proposal", { proposalId: base, reason: "やめた" });
    expect(kinds).not.toContain("single");
    expect(banners().join("")).toContain("取り下げた");
    pg.closeReview();
    const other = send("別の土台", [notes("二")]);
    send("別の続き", [title("別")], { after: other });
    pg.closeReview();
    const notices: string[] = [];
    const observer = new MutationObserver((records) => {
      for (const node of records.flatMap((record) => [...record.addedNodes]))
        notices.push((node as HTMLElement).querySelector(".pg-notice-text")?.textContent ?? "");
    });
    observer.observe(document.querySelector(".pg-notices")!, { childList: true });
    pg.proposals.tools.execute("withdraw_proposal", { proposalId: other, reason: "やめた" });
    await vi.waitFor(() => expect(notices).toEqual(["AI が「別の土台」を取り下げました（やめた）。"]));
    observer.disconnect();
  });

  it("sends back a whole comparison at once, says so once and opens only the proposal that waited", () => {
    const { a, b, c } = comparison();
    const reviews = opened();
    press(panel(), "両方差し戻す");
    expect([a, b].map((id) => pg.proposals.tools.proposalStatus(id).status)).toEqual(["rejected", "rejected"]);
    expect(reviews).toEqual([c]);
    expect(pg.notice?.text).toBe("「短くする」、「強調する」を差し戻しました。");
  });

  it("says once what a chain applied and which other proposals it left needing a rebuild", () => {
    new AssistantPanel(pg, scripted());
    const base = send("土台", [notes("一")]);
    send("続き", [title("続き")], { after: base });
    send("別の依頼", [title("別")]);
    pg.closeReview();
    press(document.querySelector(".pg-proposal-group")!, "確認");
    expect(document.querySelector(".pg-review-accept")?.textContent).toContain("2件");
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(titleText()).toBe("続き");
    expect(pg.notice?.text).toBe("「土台」、「続き」を反映しました。「別の依頼」は作り直しが必要になりました。");
    expect(pg.reviewId).toBeUndefined();
  });

  it("undoes an accept from its notice while the next review is open, and redraws that review on the result", () => {
    new AssistantPanel(pg, scripted());
    send("タイトル", [title("新しい")]);
    const next = send("ノート", [notes("メモ")]);
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(pg.reviewId).toBe(next);
    expect(titleText()).toBe("新しい");
    press(document.querySelector(".pg-notice")!, "元に戻す");
    expect(titleText()).toBe("古い");
    // The review stays on the next proposal, rebased on the document the undo left.
    expect(pg.reviewId).toBe(next);
    expect(banners().join("")).not.toContain("反映できません");
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(pg.proposals.tools.proposalStatus(next).status).toBe("accepted");
    expect(titleText()).toBe("古い");
  });

  it("takes 元に戻す off the notice once another change follows the accept, so that it never undoes that change", () => {
    new AssistantPanel(pg, scripted());
    send("タイトル", [title("新しい")]);
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    const undo = [...document.querySelectorAll<HTMLButtonElement>(".pg-notice button")].find((b) => b.textContent === "元に戻す")!;
    expect(undo).toBeTruthy();
    pg.canvas.execute([{ type: "setSlideProps", slideId: "s1", props: { notes: "あとの編集" } }]);
    expect([...document.querySelectorAll(".pg-notice button")].map((b) => b.textContent)).toEqual(["閉じる"]);
    expect(pg.notice?.text).toBe("「タイトル」を反映しました。");
    // A press that was already on its way does nothing either.
    undo.click();
    expect(pg.canvas.editor.deck.slides[0]!.notes).toBe("あとの編集");
    expect(titleText()).toBe("新しい");
  });

  it("says in the next review that it no longer applies when the undo took away what it built on", () => {
    new AssistantPanel(pg, scripted());
    send("スライドを足す", [{ type: "addSlide", id: "s2" }]);
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    const next = send("足したスライドのノート", [{ type: "setSpeakerNotes", slideId: "s2", text: "メモ" }]);
    expect(pg.reviewId).toBe(next);
    press(document.querySelector(".pg-notice")!, "元に戻す");
    expect(pg.canvas.editor.deck.slides).toHaveLength(1);
    expect(pg.reviewId).toBe(next);
    expect(banners().join("")).toContain("今の文書には反映できません");
    expect(document.querySelector<HTMLButtonElement>(".pg-review-accept")!.disabled).toBe(true);
  });

  it("counts again what waits when a waiting proposal is withdrawn, without a notice over the review", () => {
    new AssistantPanel(pg, scripted());
    send("タイトル", [title("新しい")]);
    const waiting = send("ノート", [notes("メモ")]);
    send("もう一つ", [{ type: "addSlide", id: "s2" }]);
    expect(banners().join("")).toContain("ほかに 2 件");
    pg.proposals.tools.execute("withdraw_proposal", { proposalId: waiting, reason: "依頼が変わったため" });
    expect(banners().join("")).toContain("ほかに 1 件");
    expect(pg.notice).toBeUndefined();
  });

  it("takes the count of waiting proposals away when a review opens over it, and opens what waits when pressed", () => {
    new AssistantPanel(pg, scripted());
    const first = send("タイトル", [title("新しい")]);
    const second = send("ノート", [notes("メモ")]);
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(pg.notice?.text).toBe("確認待ちの提案が 2 件あります。");
    // The person's own edit leaves the first one behind before they press 確認する.
    pg.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "title" }] });
    expect(pg.proposals.tools.proposalStatus(first).status).toBe("needs-rebuild");
    press(document.querySelector(".pg-notice")!, "確認する");
    expect(pg.reviewId).toBe(second);
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(pg.notice?.text).toBe("確認待ちの提案が 1 件あります。");
    const third = send("スライド", [{ type: "addSlide", id: "s2" }]);
    expect(pg.reviewId).toBe(third);
    expect(pg.notice).toBeUndefined();
  });

  it("tells in the editor's words when a card cannot apply or send back a proposal", () => {
    let list!: Parameters<Playground["showProposals"]>[1];
    const show = pg.showProposals.bind(pg);
    vi.spyOn(pg, "showProposals").mockImplementation((input, handlers, options) => {
      list = handlers;
      show(input, handlers, options);
    });
    new AssistantPanel(pg, scripted());
    const id = send("タイトル", [title("新しい")]);
    pg.closeReview();
    pg.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "title" }] });
    list.accept(id);
    expect(pg.notice).toEqual({ kind: "error", text: "反映できませんでした。もう一度お試しください。" });
    vi.spyOn(pg.proposals, "reject").mockImplementation(() => {
      throw new Error("The user is applying proposal p1.");
    });
    list.reject([id]);
    expect(pg.notice).toEqual({ kind: "error", text: "差し戻せませんでした。もう一度お試しください。" });
  });

  it("refuses an accept of a version the person did not see, in the editor's words", async () => {
    let review!: Parameters<Playground["openReview"]>[1];
    const open = pg.openReview.bind(pg);
    vi.spyOn(pg, "openReview").mockImplementation((input, handlers, options) => {
      review = handlers;
      open(input, handlers, options);
    });
    new AssistantPanel(pg, scripted());
    const first = send("タイトル", [title("新しい")]);
    const version = pg.canvas.editor.version;
    send("タイトル", [title("もっと新しい")], { proposalId: first });
    // A revision that arrived before the press replaced what the person saw (D10, B2).
    expect(await review.accept({ id: first, version })).toEqual({ ok: false, revised: true });
    const latest = pg.reviewId!;
    pg.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "メモ" } }] });
    expect(await review.accept({ id: latest, version })).toEqual({ ok: false, changed: true });
    pg.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "title" }] });
    // A proposal the store refuses says so in the review's own words, never in the store's.
    expect(await review.accept({ id: latest, version: pg.canvas.editor.version })).toEqual({ ok: false });
    expect(pg.proposals.tools.proposalStatus(latest).status).toBe("needs-rebuild");
  });
});

describe("conversation", () => {
  it("waits for the reply of a request before it resets the conversation", async () => {
    const send = scripted(
      () => ({ texts: ["前の回答"], toolCalls: [], stop: "end" }),
      () => ({ texts: ["次の回答"], toolCalls: [], stop: "end" }),
    );
    // The ES2023 library of the tests does not declare Promise.withResolvers.
    let answer!: () => void;
    const reply = new Promise<void>((resolve) => {
      answer = resolve;
    });
    let first = true;
    const panel = new AssistantPanel(pg, async (request) => {
      if (first) {
        first = false;
        await reply;
      }
      return send(request);
    });
    const prompt = document.querySelector<HTMLTextAreaElement>(".pg-prompt")!;
    const reset = [...document.querySelectorAll("button")].find((b) => b.textContent === "会話をリセット")!;
    const log = () => document.querySelector(".pg-log")!.textContent;
    prompt.value = "前の依頼";
    const asked = panel.ask();
    expect(reset.disabled).toBe(true);
    // Even a click that reaches the button does not reset the conversation that the reply will set.
    reset.dispatchEvent(new MouseEvent("click"));
    answer();
    await asked;
    expect(reset.disabled).toBe(false);
    expect(log()).toContain("前の回答");
    reset.click();
    expect(log()).toBe("");
    prompt.value = "次の依頼";
    await panel.ask();
    expect(send.requests[1]!.history).toEqual([]);
    expect(log()).not.toContain("前の回答");
  });
});

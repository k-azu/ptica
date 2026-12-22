// @vitest-environment happy-dom
// LLM の応答を偽物にして、tool use のループと、提案の確認・反映の流れを確かめる。
// API ごとの変換（src/server/）は server/*.test.ts で確かめる。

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

/** 決められた応答を順に返し、受け取ったリクエストを記録する。履歴には受け取った入力と応答の印を積む。 */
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
  if (request.input.kind !== "toolResults") throw new Error("tool の結果ではありません");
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
    // 会話の履歴は、開発サーバーが返したものをそのまま次に渡す。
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
    // Esc は確認を「あとで確認」で閉じる。文書は変わらず、残っている提案の数を知らせる（T4）。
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
    // 「元に戻す」は Ctrl+Z と同じ一歩を戻す（T1）。
    press(document.querySelector(".pg-notice")!, "元に戻す");
    expect(titleText()).toBe("古い");
  });

  it("opens the next proposal once the user decides on the one they are reviewing", () => {
    new AssistantPanel(pg, scripted());
    propose();
    // 別の箇所を変える、別の依頼の提案。重ならないので、この確認の後に開く。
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
    // ノートを一行変えるだけの提案はカードに全文が出るので、確認は「詳しく確認」から開く（L7）。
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

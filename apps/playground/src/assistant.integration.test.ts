// @vitest-environment happy-dom
// LLM の応答を偽物にして、tool use のループと、提案のプレビュー・承認の流れを確かめる。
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

  it("opens the review of a proposal that arrives, with the changed elements outlined", () => {
    new AssistantPanel(pg, scripted());
    propose();
    expect(pg.reviewId).toBe("p1");
    const figures = [...document.querySelectorAll(".pg-review-figure")];
    expect(figures.map((figure) => figure.querySelector(".cx-run")?.textContent)).toEqual(["古い", "新しい"]);
    expect(document.querySelectorAll(".pg-review-changed")).toHaveLength(1);
    expect(document.querySelector(".pg-proposal")?.hasAttribute("data-active")).toBe(true);
    // Esc は確認を「あとで確認」で閉じる。文書は変わらない。
    document.querySelector(".pg-review-pane")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(pg.reviewId).toBeUndefined();
    expect(titleText()).toBe("古い");
    expect(pg.proposals.tools.pending()).toHaveLength(1);
  });

  it("applies the proposal from the review and closes it", () => {
    new AssistantPanel(pg, scripted());
    propose();
    document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "ありがとう";
    document.querySelector<HTMLButtonElement>(".pg-review-accept")!.click();
    expect(titleText()).toBe("新しい");
    expect(pg.reviewId).toBeUndefined();
    expect(pg.proposals.tools.proposalStatus("p1")).toMatchObject({ status: "accepted", comment: "ありがとう" });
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

  it("rejects a proposal without changing the document", () => {
    new AssistantPanel(pg, scripted());
    propose();
    const reject = [...document.querySelectorAll<HTMLButtonElement>(".pg-proposal button")].find((b) => b.textContent === "差し戻す")!;
    reject.click();
    expect(pg.proposals.tools.pending()).toEqual([]);
    expect(titleText()).toBe("古い");
    expect(document.querySelector(".pg-proposals")?.textContent).toContain("ありません");
  });

  it("keeps a proposal that arrives while the person edits text in the list and tells about it", () => {
    new AssistantPanel(pg, scripted());
    pg.canvas.startEditing("title");
    propose();
    expect(pg.reviewId).toBeUndefined();
    expect(pg.canvas.state.mode.kind).toBe("text");
    expect(document.querySelector(".pg-proposal-notice")?.textContent).toContain("1 件");
    expect(document.querySelector(".pg-proposal")?.hasAttribute("data-new")).toBe(true);
    pg.canvas.exitMode("text");
    const preview = [...document.querySelectorAll<HTMLButtonElement>(".pg-proposal button")].find((b) => b.textContent === "確認")!;
    preview.click();
    expect(pg.reviewId).toBe("p1");
    expect(document.querySelector(".pg-proposal-notice")).toBeNull();
    expect(document.querySelector(".pg-proposal")?.hasAttribute("data-new")).toBe(false);
  });

  it("opens the review of the proposal that a request from the prompt produces while the prompt has the focus", async () => {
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
    expect(document.querySelector(".pg-proposal")?.hasAttribute("data-new")).toBe(false);
  });

  it("recognizes only its own tool calls even when a manual proposal overlaps a request", async () => {
    const panel = new AssistantPanel(
      pg,
      scripted(
        () => {
          propose();
          expect(pg.reviewId).toBeUndefined();
          document.querySelector<HTMLTextAreaElement>(".pg-json")!.value = "{}";
          panel.proposeJson();
          return call("own", "propose_edits", {
            baseVersion: 0,
            label: "依頼",
            edits: [{ type: "setPlainText", elementId: "title", text: "回答" }],
          });
        },
        () => ({ texts: [], toolCalls: [], stop: "end" }),
      ),
    );
    const prompt = document.querySelector<HTMLTextAreaElement>(".pg-prompt")!;
    prompt.focus();
    prompt.value = "依頼";
    await panel.ask();
    // 同じ文字を変える2件なので、確認画面は並べて比べる形になる。開いたのはパネル自身の依頼の提案。
    const own = pg.proposals.tools.pending().find((p) => p.label === "依頼")!;
    expect(pg.reviewId).toBe(own.id);
    expect(document.querySelector(".pg-review-bar")?.textContent).toContain("比較中");
    expect(document.querySelector(".pg-proposal[data-new]")?.textContent).toContain("変更");
  });

  it("keeps the proposal of its own request in the list when the person works on the canvas meanwhile", async () => {
    const edit = { baseVersion: 0, label: "変更", edits: [{ type: "setPlainText", elementId: "title", text: "新しい" }] };
    const panel = new AssistantPanel(
      pg,
      scripted(
        () => {
          pg.canvas.startEditing("title");
          return call("t1", "propose_edits", edit);
        },
        () => ({ texts: ["提案しました"], toolCalls: [], stop: "end" }),
      ),
    );
    document.querySelector<HTMLTextAreaElement>(".pg-prompt")!.value = "タイトルを変えて";
    await panel.ask();
    expect(pg.reviewId).toBeUndefined();
    expect(pg.canvas.state.mode.kind).toBe("text");
    expect(document.querySelector(".pg-proposal")?.hasAttribute("data-new")).toBe(true);
  });

  it("does not rebase the pending proposals or rebuild their list when only the view changes", () => {
    new AssistantPanel(pg, scripted());
    pg.canvas.startEditing("title");
    for (const text of ["一", "二", "三"])
      pg.proposals.tools.execute("propose_edits", {
        baseVersion: 0,
        label: text,
        edits: [{ type: "setPlainText", elementId: "title", text }],
      });
    pg.canvas.exitMode("text");
    pg.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "メモ" } }] });
    const list = document.querySelector(".pg-proposal");
    const rebase = vi.spyOn(pg.canvas.editor, "propose");
    pg.canvas.select(["title"]);
    pg.canvas.select([]);
    pg.canvas.view.setZoom(1.5);
    expect(rebase).not.toHaveBeenCalled();
    expect(document.querySelector(".pg-proposal")).toBe(list);
  });

  it("reviews a proposal on the current document, and tells why one no longer applies", () => {
    new AssistantPanel(pg, scripted());
    pg.canvas.startEditing("title");
    propose();
    pg.canvas.exitMode("text");
    // The person edits the same text after the proposal was made.
    pg.canvas.editor.transact({ operations: [{ type: "deleteElement", elementId: "title" }] });
    const buttons = () => [...document.querySelectorAll<HTMLButtonElement>(".pg-proposal button")];
    expect(document.querySelector(".pg-proposal-conflict")?.textContent).toContain("反映できません");
    expect(
      buttons()
        .filter((b) => b.disabled)
        .map((b) => b.textContent),
    ).toEqual(["確認", "反映"]);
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

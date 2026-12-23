// @vitest-environment happy-dom
// Checks the tool use loop and how the AI's writes meet the person's work, with scripted replies in place of the LLM.
// server/*.test.ts checks the conversion for each API (src/server/).

import { locateElement } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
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

const agent = () => ({ definitions: pg.tools.definitions, execute: pg.callTool });

describe("runAssistant", () => {
  it("reads and edits the document at once, as one undo step", async () => {
    const send = scripted(
      () => ({ ...call("t1", "read_deck", {}), texts: ["読みます"] }),
      (request) => {
        const version = toolValue(toolResults(request)[0]!).version;
        const edits = [{ type: "setPlainText", elementId: "title", text: "新しい" }];
        return call("t2", "edit_deck", { baseVersion: version, title: "変更", edits });
      },
      () => ({ texts: ["変えました"], toolCalls: [], stop: "end" }),
    );
    const events: string[] = [];
    const history = await runAssistant("タイトルを変えて", [], agent(), send, (e) => events.push(e.kind === "text" ? e.text : e.kind));

    expect(events).toEqual(["読みます", "tool", "tool", "変えました"]);
    expect(send.requests[0]!.input).toEqual({ kind: "user", text: "タイトルを変えて" });
    expect(send.requests[1]!.tools.map((t) => t.name)).toEqual([
      "read_deck",
      "edit_deck",
      "revert_change",
      "get_edit_schema",
      "get_extensions",
      "run_extension_command",
    ]);
    expect(toolResults(send.requests[1]!)[0]).toMatchObject({ id: "t1", isError: false });
    // The history the development server returned goes to the next request as it is.
    expect(send.requests[2]!.history).toEqual(send.requests[1]!.history.concat([send.requests[1]!.input, "assistant"]));
    expect(history).toHaveLength(6);
    expect(titleText()).toBe("新しい");
    pg.canvas.undo();
    expect(titleText()).toBe("古い");
    expect(pg.canvas.editor.canUndo).toBe(false);
  });

  it("returns tool errors to the model and stops on refusals", async () => {
    const send = scripted(
      () => call("t1", "edit_deck", { baseVersion: 0, title: "x", edits: [] }),
      () => ({ texts: [], toolCalls: [], stop: "refusal" }),
    );
    const events: string[] = [];
    await runAssistant("x", [], agent(), send, (e) => events.push(e.kind));
    expect(toolResults(send.requests[1]!)[0]!.isError).toBe(true);
    expect(events).toEqual(["tool", "error"]);
  });
});

describe("an edit of the AI", () => {
  const write = (text: string, baseVersion = pg.canvas.editor.version) =>
    pg.callTool("edit_deck", { baseVersion, title: "見出し", edits: [{ type: "setPlainText", elementId: "title", text }] });
  const editable = () => document.querySelector<HTMLElement>('.pg-canvas [contenteditable="true"]')!;
  const compose = (type: string, data = "") =>
    editable().dispatchEvent(Object.defineProperty(new CompositionEvent(type, { bubbles: true }), "data", { value: data }));

  it("waits while the person composes text, and gives way to what they wrote", async () => {
    pg.canvas.startEditing("title");
    compose("compositionstart");
    let done = false;
    const written = write("AI").then((result) => {
      done = true;
      return result;
    });
    await new Promise((resolve) => setTimeout(resolve, 60));
    expect([done, titleText()]).toEqual([false, "古い"]);
    compose("compositionend", "変換");
    expect(toolError(await written).code).toBe("edit-conflict");
    expect(titleText()).toContain("変換");
  });

  it("tells the AI that the person is busy when they do not finish", async () => {
    pg.canvas.startEditing("title");
    compose("compositionstart");
    const now = performance.now.bind(performance);
    let skipped = 0;
    vi.spyOn(performance, "now").mockImplementation(() => now() + skipped);
    const written = write("AI");
    skipped = 60_000;
    expect(toolError(await written).code).toBe("editor-busy");
    vi.restoreAllMocks();
    compose("compositionend");
  });

  it("is taken back after a later edit of the person, and brings the deleted image back", async () => {
    const image = { id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 8, pixelHeight: 4 } as const;
    const deck = createEmptyDeck();
    deck.assets.push(image);
    deck.slides.push(createSlide("keep"), createSlide("gone", [createImage("picture", "photo", createFrame(0, 0, 1000, 500))]));
    const bytes = new Uint8Array([1, 2, 3]);
    pg.dispose();
    pg = createPlayground(document.body.appendChild(document.createElement("div")), { deck, images: { photo: bytes }, width: 960 });
    const edits = [
      { type: "deleteSlide", slideId: "gone" },
      { type: "deleteAsset", assetId: "photo" },
    ];
    const { changeId } = toolValue(await pg.callTool("edit_deck", { baseVersion: pg.canvas.editor.version, title: "減らす", edits }));
    pg.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "keep", props: { notes: "person" } }] });
    expect(pg.tools.changes.revert(changeId)).toBe(true);
    expect(pg.canvas.editor.deck.slides.map((slide) => [slide.id, slide.notes])).toEqual([
      ["keep", "person"],
      ["gone", ""],
    ]);
    expect(pg.canvas.images.bytes("photo")).toEqual(bytes);
  });

  it("shows in the AI tab, also in a document that opens later, and never lands in the one before", async () => {
    const shown = () => [...pg.aside.querySelectorAll(".pg-change-title")].map((title) => title.textContent);
    await write("一つ目");
    await vi.waitFor(() => expect(shown()).toHaveLength(1));
    // The card takes the change back through the tools of the document that is open.
    [...pg.aside.querySelectorAll<HTMLButtonElement>(".pg-change-card button")].find((b) => b.textContent === "元に戻す")!.click();
    await vi.waitFor(() => expect(pg.tools.changes.list()).toMatchObject([{ parts: [{ applied: false }] }]));
    // The person took back what the agent wrote, so the agent reads the text again before it edits it.
    await pg.callTool("read_deck", { elementIds: ["title"] });
    const saved = pg.save();
    const busy = vi.spyOn(pg, "personBusy", "get").mockReturnValue(true);
    const late = write("遅い");
    await pg.open(saved);
    busy.mockRestore();
    expect(toolError(await late).code).toBe("base-unavailable");
    expect(pg.tools.changes.list()).toEqual([]);
    await vi.waitFor(() => expect(shown()).toEqual([]));
    // The agent read this version of the document before, and the new one starts at another.
    expect(toolError(await write("古い版", 0)).code).toBe("base-unavailable");
    await write("二つ目");
    await vi.waitFor(() => expect(shown()).toHaveLength(1));
    expect(titleText()).toBe("二つ目");
  });

  it("can be tried from the panel without an API", async () => {
    const panel = new AssistantPanel(pg, async () => {
      throw new Error("No request goes out.");
    });
    const input = document.querySelector<HTMLTextAreaElement>(".pg-json")!;
    input.value = JSON.stringify({
      baseVersion: 0,
      title: "見出し",
      edits: [{ type: "setPlainText", elementId: "title", text: "新しい" }],
    });
    await panel.editJson();
    expect(titleText()).toBe("新しい");
    input.value = "{";
    await panel.editJson();
    expect(document.querySelector(".pg-log")!.textContent).toContain("JSON として読めません");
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

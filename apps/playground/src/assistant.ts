// The tool use loop that asks an LLM to edit the document. The tools run against the Editor in the browser.
// The LLM's changes go into the document at once, and share the regular undo history.
// The development server (src/server/) hides how the APIs (Claude, OpenAI) differ, so this handles one shape, Turn.
import type { DeckTools, ToolResult } from "@ptica/llm-tools";
import type { Turn, TurnRequest } from "./server/types.ts";

/** Sends one request. The playground relays it to the development server's /api/assistant. */
export type SendTurn = (request: TurnRequest) => Promise<Turn>;

export type AssistantEvent =
  | { kind: "text"; text: string }
  | { kind: "tool"; name: string; input: unknown; result: string; isError: boolean }
  | { kind: "error"; text: string };

export const SYSTEM_PROMPT = [
  "あなたは、ユーザーといっしょにスライドを編集するアシスタントです。",
  "文書は read_deck で読み、edit_deck で編集します。編集はその場で文書に入り、ユーザーはあとから元に戻せます。",
  "ユーザーの1つの発言に対する続きの編集には、edit_deck が返した changeId を渡してください。次の発言には、直しの依頼でも渡さないでください。",
  "ユーザーも同じ文書を編集しています。edit_deck が edit-conflict を返したら、read_deck で読み直し、ユーザーの編集を残してやり直してください。",
  "ユーザーが元に戻した変更は、頼まれるまでやり直さないでください。",
  "返答は日本語で、短くまとめてください。",
].join("\n");

/** The loop stops after this many round trips, in case the tool calls never end. */
const MAX_TURNS = 12;

/**
 * Handles one request of the user. `history` is the conversation so far, in each API's own shape; the conversation after
 * the request is returned, for the next request to carry on.
 */
export async function runAssistant(
  prompt: string,
  history: unknown[],
  tools: Pick<DeckTools, "definitions"> & { execute(name: string, input: unknown): Promise<ToolResult> },
  send: SendTurn,
  onEvent: (event: AssistantEvent) => void,
): Promise<unknown[]> {
  let input: TurnRequest["input"] = { kind: "user", text: prompt };
  let current = history;
  for (let turn = 0; turn < MAX_TURNS; turn++) {
    const reply = await send({ system: SYSTEM_PROMPT, tools: tools.definitions, history: current, input });
    current = reply.history;
    for (const text of reply.texts) onEvent({ kind: "text", text });

    if (reply.stop === "refusal") {
      onEvent({ kind: "error", text: "この依頼は断られました。言い方を変えて試してください" });
      return current;
    }
    if (reply.stop === "max_tokens") {
      onEvent({ kind: "error", text: "応答が長すぎて途中で切れました" });
      return current;
    }
    if (reply.stop !== "tool_use") return current;

    // The results of the tool calls of one reply go back together.
    const results: Extract<TurnRequest["input"], { kind: "toolResults" }>["results"] = [];
    for (const { id, name, input } of reply.toolCalls) {
      const { content, isError } = await tools.execute(name, input);
      onEvent({ kind: "tool", name, input, result: content, isError });
      results.push({ id, content, isError });
    }
    input = { kind: "toolResults", results };
  }
  onEvent({ kind: "error", text: `tool の呼び出しが ${MAX_TURNS} 回を超えたので打ち切りました` });
  return current;
}

/** Sends to the development server's /api/assistant. */
export const sendViaDevServer: SendTurn = async (request) => {
  const res = await fetch("/api/assistant", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify(request),
  });
  const body = (await res.json()) as Turn | { error: string };
  if (!res.ok || "error" in body) throw new Error("error" in body ? body.error : `HTTP ${res.status}`);
  return body;
};

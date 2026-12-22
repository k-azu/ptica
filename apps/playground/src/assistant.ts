// The tool use loop that asks an LLM to edit the document. The tools run against the Editor in the browser.
// The LLM's changes become proposals, and the document does not change until the user applies one.
// The development server (src/server/) hides how the APIs (Claude, OpenAI) differ, so this handles one shape, Turn.
import type { DeckTools } from "@ptica/llm-tools";
import type { Turn, TurnRequest } from "./server/types.ts";

/** 1回分のリクエストを送る。プレイグラウンドでは開発サーバーの /api/assistant に中継する。 */
export type SendTurn = (request: TurnRequest) => Promise<Turn>;

export type AssistantEvent =
  | { kind: "text"; text: string }
  | { kind: "tool"; name: string; input: unknown; result: string; isError: boolean }
  | { kind: "error"; text: string };

export const SYSTEM_PROMPT = [
  "あなたは、ユーザーといっしょにスライドを編集するアシスタントです。",
  "文書は read_deck で読み、変更は propose_edits で提案します。提案はユーザーが内容を確認して反映したときに文書が変わるので、",
  "提案した時点では「反映しました」ではなく「提案しました」と伝えてください。",
  "propose_edits がエラーや競合を返したら、内容を読んで直し、必要なら read_deck で読み直してから提案し直してください。",
  "返答は日本語で、短くまとめてください。",
].join("\n");

/** これより多く往復したら、ループを打ち切る（tool の呼び出しが終わらない場合の安全弁）。 */
const MAX_TURNS = 12;

/**
 * ユーザーの依頼を1つ処理する。history はこれまでの会話（API ごとの形）で、処理後の会話を返す（次の依頼に引き継ぐ）。
 */
export async function runAssistant(
  prompt: string,
  history: unknown[],
  tools: Pick<DeckTools, "execute" | "definitions">,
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

    // 同じ応答の中の tool の結果は、まとめて返す。
    const results = reply.toolCalls.map((call) => {
      const result = tools.execute(call.name, call.input);
      onEvent({ kind: "tool", name: call.name, input: call.input, result: result.content, isError: result.isError });
      return { id: call.id, content: result.content, isError: result.isError };
    });
    input = { kind: "toolResults", results };
  }
  onEvent({ kind: "error", text: `tool の呼び出しが ${MAX_TURNS} 回を超えたので打ち切りました` });
  return current;
}

/** 開発サーバーの /api/assistant に送る。 */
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

// ブラウザ（会話のループ・tool の実行）と開発サーバー（LLM の API の呼び出し）の間でやり取りする形。
// API ごとの会話の履歴（history）はブラウザが持つが、中身は API の変換（claude.ts・openai.ts）だけが扱う。
import type { ToolDefinition } from "@ptica/llm-tools";

export type TurnInput =
  | { kind: "user"; text: string }
  | { kind: "toolResults"; results: { id: string; content: string; isError: boolean }[] };

export interface TurnRequest {
  system: string;
  tools: ToolDefinition[];
  /** これまでの会話（API ごとの形）。 */
  history: unknown[];
  input: TurnInput;
}

export interface Turn {
  /** input と応答を加えた会話。次のリクエストにそのまま渡す。 */
  history: unknown[];
  texts: string[];
  toolCalls: { id: string; name: string; input: unknown }[];
  stop: "tool_use" | "end" | "refusal" | "max_tokens";
}

export interface Provider {
  name: string;
  model: string;
  turn(request: TurnRequest): Promise<Turn>;
}

/** ブラウザに見せるエラー（API キーがない・利用制限など）。 */
export class ProviderError extends Error {
  readonly status: number;
  constructor(status: number, message: string) {
    super(message);
    this.status = status;
  }
}

// MCPのツールがAIへ返す誤りの本文。llm-toolsと同じく {error, code, ...} のJSONにし、
// 拡張ホスト・橋渡し・stdioのどこを通っても文字列へ包み直さない（AIがcodeで次の行動を決められるようにする）。

export type ToolErrorBody = { error: string; code?: string } & Record<string, unknown>;

export class ToolError extends Error {
  readonly body: ToolErrorBody;
  /** messageは画面に出す文言。省略時は本文のerror。 */
  constructor(body: ToolErrorBody, message = body.error) {
    super(message);
    this.name = "ToolError";
    this.body = body;
  }
}

export const toolError = (code: string, error: string, details: Record<string, unknown> = {}) => new ToolError({ error, code, ...details });

/** llm-toolsのToolResult.contentを誤りにする。JSONでなければ本文をそのまま文言にする。 */
export function toolResultError(content: string): ToolError {
  try {
    const body = JSON.parse(content) as unknown;
    if (body && typeof body === "object" && typeof (body as { error?: unknown }).error === "string")
      return new ToolError(body as ToolErrorBody);
  } catch {}
  return new ToolError({ error: content });
}

/** 例外をAIへ返す本文にする。構造を持つ誤りはそのまま、その他は文言だけを返す。 */
export function toolErrorBody(error: unknown): ToolErrorBody {
  if (error instanceof ToolError) return error.body;
  return { error: error instanceof Error ? error.message : String(error) };
}

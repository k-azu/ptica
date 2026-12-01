// OpenAI（Responses API の function calling）との変換。
import OpenAI from "openai";
import { toResponseInputItems } from "openai/lib/responses/ResponseInputItems";
import type { ResponseCreateParamsNonStreaming, ResponseInputItem, Response as ResponseObject } from "openai/resources/responses/responses";
import { type Provider, ProviderError, type Turn, type TurnRequest } from "./types.ts";

/** 既定のモデル（OpenAI の function calling の文書の例と同じ）。OPENAI_MODEL で変えられる。 */
export const OPENAI_MODEL = "gpt-6.1-sol";

type Create = (params: ResponseCreateParamsNonStreaming) => Promise<ResponseObject>;

export function openaiProvider(apiKey: string, model = OPENAI_MODEL, create?: Create): Provider {
  const client = create ? undefined : new OpenAI({ apiKey });
  const send: Create = create ?? ((params) => client!.responses.create(params));
  return {
    name: "OpenAI",
    model,
    async turn(request: TurnRequest): Promise<Turn> {
      const history = [...(request.history as ResponseInputItem[])];
      const { input } = request;
      if (input.kind === "user") history.push({ role: "user", content: input.text });
      else {
        // Responses API にはエラーの印がないが、結果の JSON に error が入っているので LLM には伝わる。
        for (const r of input.results) history.push({ type: "function_call_output", call_id: r.id, output: r.content });
      }
      let response: ResponseObject;
      try {
        response = await send({
          model,
          instructions: request.system,
          input: history,
          tools: request.tools.map((t) => ({
            type: "function" as const,
            name: t.name,
            description: t.description,
            parameters: t.input_schema,
            // 入れ子のグループ（再帰的なスキーマ）があるので strict にはしない。入力は tool の実行時に検証する。
            strict: false,
          })),
        });
      } catch (error) {
        throw toProviderError(error);
      }
      // 推論の項目も含めて、返ってきた項目をそのまま履歴に残す（推論モデルは次のリクエストで必要とする）。
      history.push(...toResponseInputItems(response.output));
      const texts: string[] = [];
      const toolCalls: Turn["toolCalls"] = [];
      let refused = false;
      for (const item of response.output) {
        if (item.type === "message") {
          for (const part of item.content) {
            if (part.type === "output_text" && part.text.trim()) texts.push(part.text);
            if (part.type === "refusal") {
              refused = true;
              texts.push(part.refusal);
            }
          }
        }
        if (item.type === "function_call") toolCalls.push({ id: item.call_id, name: item.name, input: parseArguments(item.arguments) });
      }
      const stop: Turn["stop"] = refused
        ? "refusal"
        : response.incomplete_details?.reason === "max_output_tokens"
          ? "max_tokens"
          : toolCalls.length
            ? "tool_use"
            : "end";
      return { history, texts, toolCalls, stop };
    },
  };
}

/** 引数は JSON の文字列。読めなければ文字列のまま渡し、tool の検証のエラーとして LLM に返す。 */
function parseArguments(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return text;
  }
}

function toProviderError(error: unknown): unknown {
  if (error instanceof OpenAI.AuthenticationError)
    return new ProviderError(401, "OpenAI API の認証に失敗しました。API キーを確認してください");
  if (error instanceof OpenAI.RateLimitError) {
    return new ProviderError(429, "OpenAI API の利用制限に達したか、クレジットが足りません。時間をおくか、残高を確認してください");
  }
  if (error instanceof OpenAI.APIError) return new ProviderError(error.status ?? 502, `OpenAI API のエラー: ${error.message}`);
  return error;
}

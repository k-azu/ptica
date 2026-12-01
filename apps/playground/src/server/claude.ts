// Claude（Anthropic の Messages API）との変換。
import Anthropic from "@anthropic-ai/sdk";
import { type Provider, ProviderError, type Turn, type TurnRequest } from "./types.ts";

export const CLAUDE_MODEL = "claude-opus-5-5";

type Create = (params: Anthropic.Beta.MessageCreateParamsNonStreaming) => Promise<Anthropic.Beta.BetaMessage>;

export function claudeProvider(apiKey: string, model = CLAUDE_MODEL, create?: Create): Provider {
  const client = create ? undefined : new Anthropic({ apiKey });
  const send: Create = create ?? ((params) => client!.beta.messages.create(params));
  return {
    name: "Claude",
    model,
    async turn(request: TurnRequest): Promise<Turn> {
      const history = [...(request.history as Anthropic.Beta.BetaMessageParam[])];
      const { input } = request;
      history.push(
        input.kind === "user"
          ? { role: "user", content: input.text }
          : {
              role: "user",
              // 同じ応答の中の tool の結果は、1つのメッセージにまとめて返す。
              content: input.results.map((r) => ({ type: "tool_result", tool_use_id: r.id, content: r.content, is_error: r.isError })),
            },
      );
      let message: Anthropic.Beta.BetaMessage;
      try {
        message = await send({
          model,
          max_tokens: 16000,
          system: request.system,
          messages: history,
          tools: request.tools as unknown as Anthropic.Beta.BetaTool[],
          output_config: { effort: "medium" },
          // 安全性の判定で断られたときは、サーバー側で別のモデルに切り替えて続ける。
          betas: ["server-side-fallback-2026-07-01"],
          fallbacks: "default",
        });
      } catch (error) {
        throw toProviderError(error);
      }
      // 思考のブロックなども含めて、返ってきた内容をそのまま履歴に残す。
      history.push({ role: "assistant", content: message.content });
      const texts: string[] = [];
      const toolCalls: Turn["toolCalls"] = [];
      for (const block of message.content) {
        if (block.type === "text" && block.text.trim()) texts.push(block.text);
        if (block.type === "tool_use") toolCalls.push({ id: block.id, name: block.name, input: block.input });
      }
      const stop: Turn["stop"] =
        message.stop_reason === "refusal"
          ? "refusal"
          : message.stop_reason === "max_tokens"
            ? "max_tokens"
            : toolCalls.length
              ? "tool_use"
              : "end";
      return { history, texts, toolCalls, stop };
    },
  };
}

function toProviderError(error: unknown): unknown {
  if (error instanceof Anthropic.AuthenticationError)
    return new ProviderError(401, "Claude API の認証に失敗しました。API キーを確認してください");
  if (error instanceof Anthropic.RateLimitError)
    return new ProviderError(429, "Claude API の利用制限に達しました。時間をおいて試してください");
  if (error instanceof Anthropic.APIError) return new ProviderError(error.status ?? 502, `Claude API のエラー: ${error.message}`);
  return error;
}

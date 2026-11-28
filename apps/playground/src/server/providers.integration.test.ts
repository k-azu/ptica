// API ごとの変換と、使う API・API キーの選び方を確かめる。API には接続しない（送信を偽物にする）。
import type Anthropic from "@anthropic-ai/sdk";
import { toolDefinitions } from "@ptica/llm-tools";
import type { ResponseCreateParamsNonStreaming, Response as ResponseObject } from "openai/resources/responses/responses";
import { describe, expect, it } from "vitest";
import { claudeProvider } from "./claude.ts";
import { openaiProvider } from "./openai.ts";
import { selectProvider } from "./providers.ts";
import type { TurnRequest } from "./types.ts";

const request = (input: TurnRequest["input"], history: unknown[] = []): TurnRequest => ({
  system: "sys",
  tools: toolDefinitions(),
  history,
  input,
});

describe("selectProvider", () => {
  const never = () => {
    throw new Error("コマンドは実行しないはず");
  };

  it("prefers OpenAI when both are configured, and follows LLM_PROVIDER", () => {
    const env = { OPENAI_API_KEY: "o", ANTHROPIC_API_KEY: "a" };
    expect(selectProvider(env, never)).toMatchObject({ provider: { name: "OpenAI" } });
    expect(selectProvider({ ...env, LLM_PROVIDER: "anthropic" }, never)).toMatchObject({ provider: { name: "Claude" } });
    expect(selectProvider({ ...env, LLM_PROVIDER: "gemini" }, never)).toMatchObject({ provider: null });
  });

  it("runs the key command only for the selected provider and uses the first line", () => {
    const ran: string[] = [];
    const run = (command: string) => {
      ran.push(command);
      return { ok: true as const, stdout: "sk-test\nurl: example\n" };
    };
    const selected = selectProvider(
      { OPENAI_API_KEY_COMMAND: "pass show openai/api_key", ANTHROPIC_API_KEY_COMMAND: "pass show anthropic/api_key", OPENAI_MODEL: "m" },
      run,
    );
    expect(ran).toEqual(["pass show openai/api_key"]);
    expect(selected).toMatchObject({ provider: { name: "OpenAI", model: "m" } });
  });

  it("explains why the assistant is unavailable", () => {
    expect(selectProvider({}, never)).toMatchObject({ provider: null, reason: expect.stringContaining("API キー") });
    const failed = selectProvider({ OPENAI_API_KEY_COMMAND: "false" }, () => ({ ok: false, message: "終了コード 1" }));
    expect(failed).toMatchObject({ provider: null, reason: expect.stringContaining("OPENAI_API_KEY_COMMAND") });
  });
});

describe("claudeProvider", () => {
  it("sends tool results as one user message and maps the reply", async () => {
    const sent: Anthropic.Beta.MessageCreateParamsNonStreaming[] = [];
    const provider = claudeProvider("k", "model", async (params) => {
      sent.push(structuredClone(params));
      return {
        content: [
          { type: "text", text: "読みます" },
          { type: "tool_use", id: "t2", name: "read_deck", input: {} },
        ],
        stop_reason: "tool_use",
      } as unknown as Anthropic.Beta.BetaMessage;
    });
    const turn = await provider.turn(
      request({ kind: "toolResults", results: [{ id: "t1", content: "{}", isError: true }] }, [{ role: "user", content: "x" }]),
    );
    expect(sent[0]!.messages.at(-1)).toEqual({
      role: "user",
      content: [{ type: "tool_result", tool_use_id: "t1", content: "{}", is_error: true }],
    });
    expect(sent[0]!.system).toBe("sys");
    expect(turn).toMatchObject({ texts: ["読みます"], toolCalls: [{ id: "t2", name: "read_deck", input: {} }], stop: "tool_use" });
    expect(turn.history).toHaveLength(3);
  });
});

describe("openaiProvider", () => {
  function fake(output: unknown[], extra: Partial<ResponseObject> = {}) {
    const sent: ResponseCreateParamsNonStreaming[] = [];
    const provider = openaiProvider("k", "model", async (params) => {
      sent.push(structuredClone(params));
      return { output, incomplete_details: null, ...extra } as unknown as ResponseObject;
    });
    return { provider, sent };
  }

  it("defines function tools from the shared definitions and maps function calls", async () => {
    const { provider, sent } = fake([
      { type: "reasoning", id: "r1", summary: [] },
      { type: "function_call", id: "fc1", call_id: "c1", name: "propose_edits", arguments: '{"baseVersion":0}' },
      { type: "function_call", id: "fc2", call_id: "c2", name: "read_deck", arguments: "{壊れた" },
    ]);
    const turn = await provider.turn(request({ kind: "user", text: "変えて" }));
    const params = sent[0]!;
    expect(params.instructions).toBe("sys");
    expect(params.input).toEqual([{ role: "user", content: "変えて" }]);
    expect(params.tools?.[1]).toMatchObject({ type: "function", name: "propose_edits", strict: false });
    expect(turn.stop).toBe("tool_use");
    // 引数の JSON が壊れていたら、文字列のまま渡す（tool の検証のエラーとして LLM に返る）。
    expect(turn.toolCalls).toEqual([
      { id: "c1", name: "propose_edits", input: { baseVersion: 0 } },
      { id: "c2", name: "read_deck", input: "{壊れた" },
    ]);
    // 推論の項目も含めて履歴に残す。
    expect(turn.history.map((i) => (i as { type?: string; role?: string }).type ?? (i as { role: string }).role)).toEqual([
      "user",
      "reasoning",
      "function_call",
      "function_call",
    ]);
  });

  it("returns tool results as function_call_output and detects refusals and truncation", async () => {
    const { provider, sent } = fake([
      { type: "message", id: "m1", role: "assistant", status: "completed", content: [{ type: "refusal", refusal: "できません" }] },
    ]);
    const turn = await provider.turn(request({ kind: "toolResults", results: [{ id: "c1", content: '{"error":"x"}', isError: true }] }));
    expect(sent[0]!.input).toEqual([{ type: "function_call_output", call_id: "c1", output: '{"error":"x"}' }]);
    expect(turn).toMatchObject({ stop: "refusal", texts: ["できません"] });

    const truncated = fake([], { incomplete_details: { reason: "max_output_tokens" } });
    expect((await truncated.provider.turn(request({ kind: "user", text: "x" }))).stop).toBe("max_tokens");
  });
});

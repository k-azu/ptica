// Run the unit suite on an agent Stop event and report failures to the agent.
// Codex and Claude Code send the event as JSON on stdin and read the hook result on stdout.

import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { type Runner, verify } from "./check.ts";

export type { Runner } from "./check.ts";
export interface StopInput {
  hook_event_name?: string;
  cwd?: string;
  stop_hook_active?: boolean;
}
export type StopOutput = { decision: "block"; reason: string } | { systemMessage: string } | Record<string, never>;
export function handleStop(input: StopInput, options: { root?: string; run?: Runner } = {}): StopOutput {
  if (input.hook_event_name !== undefined && input.hook_event_name !== "Stop") return {};
  const found = options.root
    ? undefined
    : spawnSync("git", ["rev-parse", "--show-toplevel"], { cwd: input.cwd ?? process.cwd(), encoding: "utf8" });
  if (found && found.status !== 0) throw new Error("作業ツリーを確認できません。");
  const result = verify(options.root ?? found!.stdout.trim(), "unit", options);
  if (result.ok) return {};
  // 修復後も再検証する。再失敗時は無限の継続を止め、未検証を明示する。
  return input.stop_hook_active
    ? { systemMessage: `単体テストの再検証も失敗しました。未検証として報告してください。${result.reason}` }
    : { decision: "block", reason: result.reason! };
}
if (import.meta.main) {
  try {
    console.log(JSON.stringify(handleStop(JSON.parse(readFileSync(0, "utf8") || "{}"))));
  } catch (error) {
    console.log(JSON.stringify({ decision: "block", reason: `Stop hook が失敗しました: ${(error as Error).message}` }));
  }
}

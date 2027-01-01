// Check types and lint on an agent Stop event when the code changed since the last passing check, and report failures to the agent.
// Codex and Claude Code send the event as JSON on stdin and read the hook result on stdout.

import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { type Runner, verify } from "./check.ts";
import { changedFiles, recordVerified, workingTree } from "./working-tree.ts";

export type { Runner } from "./check.ts";
export interface StopInput {
  hook_event_name?: string;
  cwd?: string;
  stop_hook_active?: boolean;
}
/** Files that can change the result of the type check, and those that Oxlint reads. */
const TYPED = /\.(?:[cm]?[jt]s|json|yaml)$/;
const LINTED = /\.[cm]?[jt]s$/;
export type StopOutput = { decision: "block"; reason: string } | { systemMessage: string } | Record<string, never>;
export function handleStop(input: StopInput, options: { root?: string; run?: Runner } = {}): StopOutput {
  if (input.hook_event_name !== undefined && input.hook_event_name !== "Stop") return {};
  const found = options.root
    ? undefined
    : spawnSync("git", ["rev-parse", "--show-toplevel"], { cwd: input.cwd ?? process.cwd(), encoding: "utf8" });
  if (found && found.status !== 0) throw new Error("Cannot inspect the working tree.");
  const root = options.root ?? found!.stdout.trim();
  const tree = workingTree(root);
  const changed = tree ? changedFiles(root, tree) : undefined;
  if (tree && changed && !changed.some((file) => TYPED.test(file))) {
    // Keep the record current, so that the next comparison stays short.
    mkdirSync(resolve(root, ".harness"), { recursive: true });
    recordVerified(root, "stop", tree);
    return {};
  }
  const linted = changed?.filter((file) => LINTED.test(file) && existsSync(resolve(root, file)));
  // A long list costs more than linting everything.
  const files = linted && linted.length <= 200 ? linted : undefined;
  const result = verify(root, "stop", { ...options, files });
  if (result.ok) return {};
  // The running check covers other content or more steps, so waiting for it or blocking on it would not help. The next Stop checks again.
  if (result.busy) return { systemMessage: "Another check is running, so the Stop hook did not check the types." };
  // Check again after a repair. If that fails too, stop the cycle and say that the change is unverified.
  return input.stop_hook_active
    ? { systemMessage: `The type and lint recheck also failed. Report the change as unverified. ${result.reason}` }
    : { decision: "block", reason: result.reason! };
}
if (import.meta.main) {
  try {
    console.log(JSON.stringify(handleStop(JSON.parse(readFileSync(0, "utf8") || "{}"))));
  } catch (error) {
    console.log(JSON.stringify({ decision: "block", reason: `Stop hook failed: ${(error as Error).message}` }));
  }
}

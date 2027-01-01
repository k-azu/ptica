// Fix and format the files identified by an agent's edit event, and report the lint errors that remain.
// Codex and Claude Code send PostToolUse JSON on stdin and read the hook result on stdout.

import { spawnSync } from "node:child_process";
import { existsSync, readFileSync, realpathSync, statSync } from "node:fs";
import { isAbsolute, relative, resolve } from "node:path";

export interface EditInput {
  hook_event_name?: string;
  tool_name?: string;
  tool_input?: { file_path?: string; command?: string };
  cwd?: string;
}
export function editedFiles(input: EditInput, root: string): string[] {
  const names: string[] = [];
  if (["Edit", "Write"].includes(input.tool_name ?? "") && input.tool_input?.file_path) names.push(input.tool_input.file_path);
  if (input.tool_name === "apply_patch") {
    for (const line of (input.tool_input?.command ?? "").split("\n")) {
      const match = /^\*\*\* (?:Add File|Update File|Move to): (.+)$/.exec(line);
      if (match) names.push(match[1]!);
    }
  }
  const canonicalRoot = realpathSync(root);
  return [...new Set(names.map((name) => resolve(input.cwd ?? root, name)))].filter((path) => {
    if (!existsSync(path) || !statSync(path).isFile()) return false;
    const local = relative(canonicalRoot, realpathSync(path));
    return local !== ".." && !local.startsWith("../") && !isAbsolute(local) && !/^(?:\.git|note|out|node_modules)(?:\/|$)/.test(local);
  });
}
/** Starts the tools without pnpm, which would take longer than the tools themselves. */
function fixAndFormat(files: string[], root: string): void {
  const run = (tool: string, args: string[]) => {
    const result = spawnSync(resolve(root, "node_modules/.bin", tool), [...args, "--no-error-on-unmatched-pattern", ...files], {
      cwd: root,
      encoding: "utf8",
      timeout: 15_000,
    });
    return result.status === 0 ? "" : result.stdout || result.stderr || result.error?.message || `${tool} failed.`;
  };
  // An import or a variable is often added one edit before its use, so leave unused ones to the Stop hook.
  const lint = run("oxlint", ["--fix", "--deny-warnings", "--allow=no-unused-vars", "--format=agent"]);
  // Format even when lint errors remain.
  const format = run("oxfmt", []);
  if (lint || format) throw new Error([lint, format].filter(Boolean).join("\n"));
}
export function handleEdit(input: EditInput, root: string, run: (files: string[], root: string) => void = fixAndFormat) {
  if (input.hook_event_name !== undefined && input.hook_event_name !== "PostToolUse") return {};
  const files = editedFiles(input, root);
  if (files.length) run(files, root);
  return {};
}
if (import.meta.main) {
  try {
    const input = JSON.parse(readFileSync(0, "utf8") || "{}") as EditInput;
    const git = spawnSync("git", ["rev-parse", "--show-toplevel"], { cwd: input.cwd ?? process.cwd(), encoding: "utf8" });
    if (git.status !== 0) throw new Error("Cannot inspect the working tree.");
    console.log(JSON.stringify(handleEdit(input, git.stdout.trim())));
  } catch (error) {
    console.log(JSON.stringify({ decision: "block", reason: `Formatting and lint after the edit failed: ${(error as Error).message}` }));
  }
}

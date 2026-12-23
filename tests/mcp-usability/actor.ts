// Run an isolated MCP-only actor. The scripted reference exercises the same stdio server without a model.
import { execFile } from "node:child_process";
import { readFileSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { promisify } from "node:util";
import { changeStages, followUpRequest, isChangeTask } from "./changes.ts";
import type { Language } from "./language.ts";
import { reference } from "./reference.ts";
import { requests, type Task } from "./tasks.ts";

export type Actor = "reference" | "claude" | "codex";
const baseInstructions =
  "Use the Ptica MCP tools to carry out the request in the user's open documents. End with a short answer to the user.";
/** The body of skills/ptica/SKILL.md, without the front matter that only serves to discover the skill. */
export const skillGuide = readFileSync(join(import.meta.dirname, "../../skills/ptica/SKILL.md"), "utf8")
  .replace(/^---\n[\s\S]*?\n---\n/, "")
  .trim();
/**
 * The system instructions of a trial. With the skill, they include the skill's guide, as when a host has loaded the
 * skill. The trial's CLI runs without its own tools, so it cannot load the skill by itself.
 */
export function instructionsFor(skill: boolean) {
  return skill ? `${baseInstructions}\n\n${skillGuide}` : baseInstructions;
}
/** The conditions that a trial holds fixed: the language of the requests and whether the skill is loaded. */
export type Condition = { language: Language; skill: boolean };
// CLI prompts are passed as arguments. Codex also reads piped input until EOF before starting a turn.
export async function runCli(command: string, args: string[], directory: string, signal: AbortSignal) {
  const result = promisify(execFile)(command, args, {
    cwd: directory,
    signal,
    maxBuffer: 8 * 1024 * 1024,
    killSignal: "SIGKILL",
  });
  result.child.stdin?.end();
  return result;
}

/** What the CLI reports about a turn: the models that served it, keyed by their resolved IDs, and its usage and cost. */
export type ActorUsage = { models: unknown; usage: unknown; costUsd: unknown; turns: unknown };
export type ActorTurn = { answer: string; usage: ActorUsage | null };

/** The user request of one turn: the task, or what the user asks next. */
export function actorRequest(task: Task, followUp: boolean, language: Language = "en") {
  return followUp && isChangeTask(task) ? followUpRequest(task, language) : requests[language][task];
}

/** What the actor is told in each turn of a task, also in one that a trial ends before. */
export function trialPrompts(task: Task, { language, skill }: Condition) {
  const turns = isChangeTask(task) && changeStages[task].follow ? [false, true] : [false];
  return turns.map((followUp) => ({ instructions: instructionsFor(skill), request: actorRequest(task, followUp, language) }));
}

/** The CLI's own version line, recorded with each report. */
export async function actorVersion(actor: Actor) {
  if (actor === "reference") return null;
  const { stdout } = await runCli(actor, ["--version"], process.cwd(), AbortSignal.timeout(30_000));
  return stdout.trim();
}

export async function runActor(
  actor: Actor,
  model: string,
  task: Task,
  directory: string,
  server: { command: string; args: string[] },
  signal: AbortSignal,
  followUp: boolean,
  condition: Condition,
  variant?: string,
): Promise<ActorTurn> {
  const request = actorRequest(task, followUp, condition.language);
  if (actor === "reference") return { answer: await reference(task, server, signal, followUp, condition.language, variant), usage: null };
  const instructions = instructionsFor(condition.skill);
  const prompt = `${instructions}\n\n${request}`;
  if (actor === "claude") {
    const config = JSON.stringify({ mcpServers: { ptica: server } });
    const { stdout } = await runCli(
      "claude",
      [
        "-p",
        "--restricted",
        "--strict-mcp-config",
        "--mcp-config",
        config,
        "--tools",
        "",
        "--allowedTools",
        "mcp__ptica",
        "--no-session-persistence",
        "--model",
        model,
        "--output-format",
        "json",
        "--system-prompt",
        instructions,
        request,
      ],
      directory,
      signal,
    );
    const output = JSON.parse(stdout);
    if (output.is_error || typeof output.result !== "string") throw new Error("Claude did not complete the trial.");
    return {
      answer: output.result as string,
      usage: {
        models: output.modelUsage ?? null,
        usage: output.usage ?? null,
        costUsd: output.total_cost_usd ?? null,
        turns: output.num_turns ?? null,
      },
    };
  }
  const args = [
    "-a",
    "never",
    "exec",
    "--ephemeral",
    "--ignore-user-config",
    "--ignore-rules",
    "--skip-git-repo-check",
    "--sandbox",
    "read-only",
    "--disable",
    "shell_tool",
    "--disable",
    "unified_exec",
    "--disable",
    "plugins",
    "--disable",
    "image_generation",
    "--disable",
    "multi_agent",
    "-c",
    'web_search="disabled"',
    "-c",
    "project_doc_max_bytes=0",
    "-c",
    `mcp_servers.ptica.command=${JSON.stringify(server.command)}`,
    "-c",
    `mcp_servers.ptica.args=${JSON.stringify(server.args)}`,
    "-c",
    "mcp_servers.ptica.required=true",
    "-c",
    'mcp_servers.ptica.default_tools_approval_mode="approve"',
    "--model",
    model,
    "--output-last-message",
    join(directory, "answer.txt"),
    prompt,
  ];
  await runCli("codex", args, directory, signal);
  return { answer: await readFile(join(directory, "answer.txt"), "utf8"), usage: null };
}

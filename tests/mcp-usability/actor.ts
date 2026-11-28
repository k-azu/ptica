// Run an isolated MCP-only actor. The scripted reference exercises the same stdio server without a model.
import { execFile } from "node:child_process";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { promisify } from "node:util";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { CHART_ID } from "@ptica/extension-chart";
import { requestedNote, requests, type Task } from "./tasks.ts";

export type Actor = "reference" | "claude" | "codex";
const instructions =
  "Use only the Ptica MCP tools to edit the open presentation. Leave the proposal for the user to approve. End with just the single proposal ID you recommend.";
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

export async function runActor(
  actor: Actor,
  model: string,
  task: Task,
  directory: string,
  server: { command: string; args: string[] },
  signal: AbortSignal,
) {
  if (actor === "reference") return reference(task, server, signal);
  const prompt = `${instructions}\n\n${requests[task]}`;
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
        requests[task],
      ],
      directory,
      signal,
    );
    const output = JSON.parse(stdout);
    if (output.is_error || typeof output.result !== "string") throw new Error("Claude did not complete the trial.");
    return output.result as string;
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
  return readFile(join(directory, "answer.txt"), "utf8");
}
async function reference(task: Task, server: { command: string; args: string[] }, signal: AbortSignal) {
  const client = new Client({ name: "ptica-reference", version: "1" });
  try {
    await client.connect(new StdioClientTransport({ ...server, stderr: "pipe" }));
    await client.listTools();
    async function call(name: string, args: Record<string, unknown>, expectedError = false) {
      const result = await client.callTool({ name, arguments: args }, undefined, { signal });
      if (!Array.isArray(result.content) || result.content[0]?.type !== "text" || !!result.isError !== expectedError)
        throw new Error(`Unexpected reference response from ${name}: ${JSON.stringify(result.content).slice(0, 400)}`);
      return JSON.parse(result.content[0].text);
    }
    const document = (await call("list_documents", {})).documents[0].document;
    const read = () => call("read_deck", { document, slideId: "support", includeModel: true });
    let view = await read();
    const propose = (edits: unknown[], expectedError = false) =>
      call("propose_edits", { document, baseVersion: view.version, label: "Support review", edits }, expectedError);
    if (task === "native-chart") {
      await call("get_edit_schema", { type: "addContent" });
      return (
        await propose([
          {
            type: "addContent",
            slideId: "support",
            content: {
              type: "custom",
              id: "volume-chart",
              extension: CHART_ID,
              x: 64,
              y: 90,
              width: 460,
              height: 210,
              input: {
                kind: "bar",
                title: "Monthly inquiries",
                categories: ["January", "February", "March", "April"],
                series: [{ name: "Inquiries", values: [120, 135, 160, 150], color: { kind: "theme", value: "accent1" } }],
              },
            },
          },
        ])
      ).proposalId as string;
    }
    const append = () => [{ type: "setSlideProps", slideId: "support", props: { notes: `${view.slide.notes} ${requestedNote}` } }];
    await propose(append(), true);
    view = await read();
    return (await propose(append())).proposalId as string;
  } finally {
    await client.close();
  }
}

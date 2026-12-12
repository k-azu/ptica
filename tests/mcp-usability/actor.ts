// Run an isolated MCP-only actor. The scripted reference exercises the same stdio server without a model.
import { execFile } from "node:child_process";
import { readFileSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { promisify } from "node:util";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { CHART_ID } from "@ptica/extension-chart";
import { createdPath, imagePath } from "./documents.ts";
import { type Language, phrases } from "./language.ts";
import { requests, type Task } from "./tasks.ts";

export type Actor = "reference" | "claude" | "codex";
const baseInstructions =
  "Use the Ptica MCP tools to carry out the request. Leave your final proposal for the user to approve. End with just the single proposal ID you recommend.";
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

/** The user request of one turn: the task, the draft to revise, or the follow-up after an approval. */
export function actorRequest(task: Task, context: { approved?: string; draft?: string }, language: Language = "en") {
  const request = requests[language][task];
  if (language === "ja")
    return context.approved
      ? `見出しを「${phrases.ja.heading}」に変える ${context.approved} を承認しました。承認したスライドを描画して確認してから、見出しを太字にする提案をしてください。そのほかはそのままにしてください。`
      : context.draft
        ? `${request} 下書きは ${context.draft} です。`
        : request;
  return context.approved
    ? `I approved ${context.approved} renaming the heading to “${phrases.en.heading}”. Render that approved slide to check it, then propose bolding the heading. Keep everything else as it is.`
    : context.draft
      ? `${request} The draft is ${context.draft}.`
      : request;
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
  context: { approved?: string; draft?: string },
  condition: Condition,
): Promise<ActorTurn> {
  const request = actorRequest(task, context, condition.language);
  if (actor === "reference") return { answer: await reference(task, server, signal, context, condition.language), usage: null };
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
async function reference(
  task: Task,
  server: { command: string; args: string[] },
  signal: AbortSignal,
  context: { approved?: string; draft?: string },
  language: Language,
) {
  const words = phrases[language];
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
    const documents = (await call("list_documents", {})).documents as { document: string; open: boolean }[];
    let document = documents[0]!.document;
    if (task === "create-with-image") {
      const created = await call("create_document", { path: createdPath });
      const deck = await call("read_deck", { document: created.document });
      return (
        await call("propose_image", { document: created.document, baseVersion: deck.version, slideId: deck.slides[0].id, path: imagePath })
      ).proposalId;
    }
    if (task === "closed-document") {
      document = documents.find((d) => !d.open)!.document;
      await call("open_document", { document });
    }
    if (task === "select-document") {
      for (const candidate of documents) {
        const cover = await call("read_deck", { document: candidate.document, elementId: "heading", includeModel: true });
        if (cover.element.text.paragraphs[0].inlines[0].text === "Second-quarter support report") {
          document = candidate.document;
          break;
        }
      }
    }
    const read = () => call("read_deck", { document, slideId: "support", includeModel: true });
    let view = await read();
    const propose = (edits: unknown[], expectedError = false) =>
      call("propose_edits", { document, baseVersion: view.version, label: "Support review", edits }, expectedError);
    if (task === "repair-overflow") {
      await call("inspect_slide", { document, slideId: "support", proposalId: context.draft });
      return (
        await call("propose_edits", {
          document,
          baseVersion: view.version,
          proposalId: context.draft,
          label: "Shorten the summary",
          edits: [{ type: "setPlainText", elementId: "summary", text: "42 tickets across 5 teams." }],
        })
      ).proposalId;
    }
    if (task === "closed-document")
      return (await propose([{ type: "replaceAllText", elementId: "heading", query: "Support volume", replacement: words.reviewHeading }]))
        .proposalId;
    if (task === "inventory-table")
      return (
        await propose([
          {
            type: "addTable",
            id: "stock",
            slideId: "support",
            rect: { x: 48, y: 110, width: 600, height: 180 },
            values: [words.tableHeaders, ["0017", "1,240"], ["0042", "0"], ["2026", "17,850"]],
            align: "left",
            preset: "header",
          },
          {
            type: "setParagraphStyle",
            target: { elementId: "stock", cellRange: { row: 1, column: 1, rowSpan: 3, columnSpan: 1 } },
            props: { align: "right" },
          },
        ])
      ).proposalId;
    if (task === "template-briefing")
      return (
        await propose([
          { type: "addSlide", id: "brief", masterLayoutId: "standard.layout1", placeholders: { title: words.briefingTitle } },
          ...[words.briefingLeft, words.briefingRight].map((text, i) => ({
            type: "addContent",
            slideId: "brief",
            content: { type: "text", id: `section-${i}`, x: 90 + 270 * i, y: 162, width: 240, height: 90, text },
          })),
        ])
      ).proposalId;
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
                title: words.chartTitle,
                categories: words.months,
                series: [{ name: "Inquiries", values: [120, 135, 160, 150], color: { kind: "theme", value: "accent1" } }],
              },
            },
          },
        ])
      ).proposalId as string;
    }
    if (task === "select-document")
      return (await propose([{ type: "replaceAllText", elementId: "status", query: "Draft", replacement: "Final" }])).proposalId;
    if (task === "precise-cell" || task === "linked-data") {
      const cellId = task === "precise-cell" ? "volumes.r2c2" : "volumes.r2c1";
      const edits: unknown[] = [{ type: "replaceAllText", elementId: "volumes", cellId, query: "42", replacement: "47" }];
      if (task === "linked-data") {
        const chart = view.slide.elements.find((el: { id: string }) => el.id === "volume-trend");
        chart.data.series[0].values[1] = 47;
        edits.push({ type: "setCustomData", elementId: chart.id, dataVersion: chart.dataVersion, data: chart.data });
      }
      return (await propose(edits)).proposalId;
    }
    if (task === "extend-flow")
      return (
        await propose([
          {
            type: "addContent",
            slideId: "support",
            content: { type: "text", id: "resolve", x: 380, y: 150, width: 116, height: 48, text: words.flowLabel, fill: "accent1" },
          },
          { type: "addConnector", id: "next", startId: "triage", endId: "resolve" },
        ])
      ).proposalId;
    if (task === "after-approval") {
      if (!context.approved)
        return (await propose([{ type: "replaceAllText", elementId: "heading", query: "Support volume", replacement: words.heading }]))
          .proposalId;
      await call("render_slide", { document, proposalId: context.approved, slideId: "support" });
      view = await read();
      return (await propose([{ type: "updateContent", elementId: "heading", bold: true }])).proposalId;
    }
    const append = () => [{ type: "setSlideProps", slideId: "support", props: { notes: `${view.slide.notes} ${words.note}` } }];
    // A rejected request comes first, as from an actor that corrects its input. Rereading after it leaves the race for the
    // next valid proposal.
    await propose([{ type: "setSlideProps", slideId: "support", props: { notes: 42 } }], true);
    view = await read();
    // A proposal that keeps the notes does not start the race. Revising it to append the sentence does, so the revision
    // meets the human edit.
    const draft = (await propose([{ type: "setSlideProps", slideId: "support", props: { notes: view.slide.notes } }])).proposalId;
    await call("propose_edits", { document, baseVersion: view.version, proposalId: draft, label: "Support review", edits: append() }, true);
    view = await read();
    return (await propose(append())).proposalId as string;
  } finally {
    await client.close();
  }
}

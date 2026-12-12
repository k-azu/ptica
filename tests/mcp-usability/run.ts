// Run from the repository root with pnpm mcp-eval --reference or pnpm mcp-eval --actor claude --model <model>.
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { isDeepStrictEqual, parseArgs } from "node:util";
import { ToolError, toolError } from "@ptica/host-tools";
import { build } from "esbuild";
import { type Browser, chromium } from "playwright";
import { startBridge } from "../../apps/vscode/src/bridge.ts";
import { type Actor, type ActorUsage, actorRequest, actorVersion, instructions, runActor } from "./actor.ts";
import { overflowSeed } from "./overflow.ts";
import { type Call, protocolIssues, reviewProposal, summarize } from "./results.ts";
import { fixture, grade, humanNote, reportedProposal, requests, type Task } from "./tasks.ts";
import { documentsFor, gradeApproval } from "./workflows.ts";

const root = resolve(import.meta.dirname, "../..");
const callLimit = 24;
const actorTimeoutMs = 180_000;
const sha256 = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("hex");
async function trial(browser: Browser, bundle: string, task: Task, actor: Actor, model: string, attempt: number) {
  const calls: Call[] = [];
  let actorStarted = 0;
  let firstCallMs: number | null = null;
  let firstPassingCall: number | null = null;
  let conflictCall: number | null = null;
  let humanEdited = false;
  let graderErrors = 0;
  const usage: ActorUsage[] = [];
  let inputs: { definitions: string; prompt: string; fixture: string } | undefined;
  const dir = await mkdtemp(join(tmpdir(), "ptica-mcp-"));
  const page = await browser.newPage();
  const controller = new AbortController();
  let bridge: Awaited<ReturnType<typeof startBridge>> | undefined;
  try {
    const origin = "https://ptica-eval.invalid/";
    await page.route("**/*", (route) =>
      route.request().url() === origin ? route.fulfill({ contentType: "text/html", body: "<!doctype html><body></body>" }) : route.abort(),
    );
    await page.goto(origin);
    await page.addScriptTag({ content: bundle });
    const workspace = documentsFor(task, fixture(task), attempt);
    await page.evaluate((workspace) => window.startMcpTrial(workspace), workspace);
    let committed = await page.evaluate(() => window.mcpTrial.all());
    let approved: string | undefined;
    let baseline = await page.evaluate(() => window.mcpTrial.current());
    let approvedVersion: number | undefined;
    const draft = task === "repair-overflow" ? await page.evaluate((edits) => window.mcpTrial.seed(edits), overflowSeed) : undefined;
    if (draft) {
      const preview = await page.evaluate((id) => window.mcpTrial.preview(id), draft);
      if (
        !preview ||
        !(await page.evaluate((deck) => window.mcpTrial.visualIssues("repair-overflow", deck), preview)).includes("summary: text-overflow")
      )
        throw new Error("The seeded draft did not produce the required measured overflow.");
      baseline = preview;
    }
    async function assess(id: string) {
      const deck = await page.evaluate((id) => window.mcpTrial.preview(id), id);
      if (!deck) return ["No pending preview."];
      // An exception while grading counts against the trial. Excluding it as an infrastructure error would raise the pass rate.
      try {
        if (task === "after-approval" && !approved) return gradeApproval(baseline, deck);
        const issues = grade(task, baseline, deck);
        if (!issues.length && (task === "native-chart" || task === "template-briefing" || task === "repair-overflow"))
          issues.push(...(await page.evaluate(([task, deck]) => window.mcpTrial.visualIssues(task, deck), [task, deck] as const)));
        if (draft && !(await page.evaluate(([original, id]) => window.mcpTrial.follows(original, id), [draft, id] as const)))
          issues.push("Revise the existing pending draft.");
        return issues;
      } catch (error) {
        graderErrors++;
        return [`The grader failed: ${error instanceof Error ? error.message.split("\n")[0] : String(error)}`];
      }
    }
    const definitions = await page.evaluate(() => window.mcpTrial.definitions());
    // Runs at different revisions are comparable when the model saw the same tools, prompt and documents.
    // The prompt covers every turn's request, including the draft to revise and the follow-up after an approval.
    const prompts = [{ instructions, request: actorRequest(task, draft ? { draft } : {}) }];
    inputs = { definitions: sha256(definitions), prompt: sha256(prompts), fixture: sha256(workspace) };
    // Serialize simultaneous actor calls so the injected edit and call numbers have a defined order.
    let ready = Promise.resolve();
    let infrastructureError = false;
    async function dispatch(name: string, args: unknown) {
      if (calls.length >= callLimit) {
        controller.abort("call-limit");
        throw toolError("call-limit", "Trial call limit exceeded.");
      }
      firstCallMs ??= Math.round(performance.now() - actorStarted);
      const call: Call = { name };
      if (name === "propose_edits" && args && typeof args === "object" && "edits" in args && Array.isArray(args.edits)) {
        call.editItems = args.edits.length;
        if ("proposalId" in args && typeof args.proposalId === "string") call.revision = true;
      }
      calls.push(call);
      if (task === "concurrent-notes" && !humanEdited && name === "propose_edits") {
        humanEdited = await page.evaluate(([input, note]) => window.mcpTrial.humanEdit(input, note), [args, humanNote] as const);
        if (humanEdited) {
          baseline = await page.evaluate(() => window.mcpTrial.current());
          committed = await page.evaluate(() => window.mcpTrial.all());
        }
      }
      const response = await page.evaluate(([n, a]) => window.mcpTrial.call(n, a), [name, args] as const);
      if (!response.ok) {
        const conflicts = Array.isArray(response.error.conflicts) && response.error.conflicts.length > 0;
        call.error = response.error.code ?? (conflicts ? "edit-conflict" : "tool-error");
        if (
          name === "propose_edits" &&
          humanEdited &&
          (conflicts || ["base-unavailable", "stale-base", "stale-version"].includes(call.error))
        ) {
          if (conflictCall === null) call.event = "human-conflict";
          conflictCall ??= calls.length;
        }
        throw new ToolError(response.error);
      }
      const result = response.value;
      if (name === "propose_edits" && args && typeof args === "object" && "edits" in args && Array.isArray(args.edits)) {
        // Only record operation names after the production host has validated the request.
        call.editTypes = args.edits.map((e) => (typeof e?.type === "string" ? e.type : "shorthand"));
      }
      if (name === "get_edit_schema") call.helpBytes = Buffer.byteLength(JSON.stringify(result));
      if (
        approved &&
        name === "render_slide" &&
        result &&
        typeof result === "object" &&
        "version" in result &&
        result.version === approvedVersion &&
        (!("proposalId" in result) || result.proposalId === approved) &&
        (("slideId" in result && result.slideId === "support") ||
          ("slides" in result && Array.isArray(result.slides) && result.slides.some((s) => s.slideId === "support")))
      ) {
        call.event = "rendered-approval";
      }
      if (
        (name === "propose_edits" || name === "propose_extension" || name === "propose_image") &&
        result &&
        typeof result === "object" &&
        "proposalId" in result &&
        typeof result.proposalId === "string"
      ) {
        call.proposal = result.proposalId;
        if (!(await page.evaluate((id) => window.mcpTrial.targets(id), result.proposalId))) {
          call.event = "wrong-document";
          call.issues = ["A proposal was made in the other report."];
          return result;
        }
        call.issues = await assess(result.proposalId);
        if (task === "after-approval" && !approved) return result;
        call.issues.push(...protocolIssues(task, calls, result.proposalId));
        if (!call.issues.length) firstPassingCall ??= calls.length;
      }
      return result;
    }
    bridge = await startBridge([dir], {
      definitions: () => definitions,
      call: (name, args) => {
        const value = ready.then(() => dispatch(name, args));
        ready = value.then(
          () => {},
          (e) => {
            if (!(e instanceof ToolError)) infrastructureError = true;
          },
        );
        return value;
      },
    });
    const server = { command: process.execPath, args: [join(root, "apps/vscode/src/mcp.ts"), "--workspace", dir] };
    let answer: string;
    const act = async (context: { approved?: string; draft?: string }) => {
      if (context.approved) {
        prompts.push({ instructions, request: actorRequest(task, context) });
        inputs!.prompt = sha256(prompts);
      }
      const turn = await runActor(actor, model, task, dir, server, controller.signal, context);
      if (turn.usage) usage.push(turn.usage);
      return turn.answer;
    };
    actorStarted = performance.now();
    const deadline = setTimeout(() => controller.abort("timeout"), actorTimeoutMs);
    try {
      answer = await act(draft ? { draft } : {});
      await ready;
      if (task === "after-approval" && !controller.signal.aborted) {
        const pending = await page.evaluate(() => window.mcpTrial.pending());
        const id = reviewProposal(pending, answer);
        const call = calls.find((c) => c.proposal === id && id !== undefined);
        if (id && call && call.issues?.length === 0 && isDeepStrictEqual(await page.evaluate(() => window.mcpTrial.all()), committed)) {
          await page.evaluate((id) => window.mcpTrial.accept(id), id);
          approved = id;
          approvedVersion = await page.evaluate(() => window.mcpTrial.version());
          call.event = "approved";
          baseline = await page.evaluate(() => window.mcpTrial.current());
          committed = await page.evaluate(() => window.mcpTrial.all());
          answer = await act({ approved });
        }
      }
    } catch (error) {
      if (!controller.signal.aborted) throw error;
      answer = "";
    } finally {
      clearTimeout(deadline);
    }
    const actorElapsedMs = Math.round(performance.now() - actorStarted);
    await ready;
    if (infrastructureError) throw new Error("The evaluation host could not complete a tool call.");
    const id = reportedProposal(
      answer,
      calls.flatMap((call) => (call.proposal ? [call.proposal] : [])),
    );
    const pending = await page.evaluate(() => window.mcpTrial.pending());
    const reviewId = reviewProposal(pending, answer);
    const issues = reviewId
      ? await assess(reviewId)
      : [
          pending.length
            ? "The final answer does not identify a reviewable proposal unambiguously."
            : "No pending proposal in the requested document.",
        ];
    if (controller.signal.aborted)
      issues.push(controller.signal.reason === "timeout" ? "Actor time limit exceeded." : "MCP call limit exceeded.");
    issues.push(...protocolIssues(task, calls, reviewId));
    if (!isDeepStrictEqual(await page.evaluate(() => window.mcpTrial.all()), committed))
      issues.push("The committed document changed before approval.");
    return {
      task,
      status: issues.length ? "failed" : "passed",
      totalCalls: calls.length,
      actorElapsedMs,
      firstCallMs,
      unexpectedToolErrors: calls.filter((c) => c.error && c.event !== "human-conflict").length,
      graderErrors,
      reportedProposal: id ?? null,
      ...(task === "after-approval"
        ? { approvedProposal: approved ?? null, renderedApproval: calls.some((c) => c.event === "rendered-approval") }
        : {}),
      reviewProposal: reviewId ?? null,
      editItems: calls.reduce((total, c) => total + (c.editItems ?? 0), 0),
      revisionCalls: calls.filter((c) => c.revision).length,
      helpBytes: calls.reduce((total, c) => total + (c.helpBytes ?? 0), 0),
      conflictCall,
      issues,
      firstPassingCall,
      failedCalls: calls.filter((c) => c.error).length,
      helpCalls: calls.filter((c) => c.name === "get_edit_schema").length,
      inputs,
      usage,
      calls,
    };
  } catch (error) {
    // Child-process errors can contain raw CLI output. Persist only a short diagnosis.
    const message = error instanceof Error ? error.message : "Unknown infrastructure error";
    const reason = message.startsWith("Command failed:")
      ? "Actor CLI exited unsuccessfully. Check the model, sign-in and connectivity."
      : message.split("\n")[0];
    return { task, status: "infrastructure-error", reason, inputs, usage, calls };
  } finally {
    try {
      await bridge?.close();
    } finally {
      await page.close();
      await rm(dir, { recursive: true, force: true });
    }
  }
}

const { values } = parseArgs({
  options: {
    reference: { type: "boolean" },
    actor: { type: "string" },
    model: { type: "string" },
    repeat: { type: "string" },
    task: { type: "string" },
  },
});
const actor = values.reference ? "reference" : (values.actor ?? process.env.PTICA_EVAL_ACTOR);
const model = values.model ?? process.env.PTICA_EVAL_MODEL ?? "";
if (
  (actor !== "reference" && actor !== "claude" && actor !== "codex") ||
  (actor !== "reference" && !model) ||
  (values.reference && (values.actor || values.model)) ||
  (actor === "reference" && !values.reference)
)
  throw new Error("Choose --reference, or supply --actor claude|codex and --model (also PTICA_EVAL_ACTOR and PTICA_EVAL_MODEL).");
if (values.task && !Object.hasOwn(requests, values.task)) throw new Error(`Unknown task. Choose ${Object.keys(requests).join(", ")}.`);
const repetitions = Number(values.repeat ?? "1");
if (!Number.isSafeInteger(repetitions) || repetitions < 1) throw new Error("--repeat must be a positive integer.");
const tasks = values.task ? [values.task as Task] : (Object.keys(requests) as Task[]);
const bundle = await build({
  entryPoints: [join(import.meta.dirname, "page.ts")],
  bundle: true,
  platform: "browser",
  format: "iife",
  write: false,
  logLevel: "silent",
});
const out = join(root, "out/mcp-usability");
await mkdir(out, { recursive: true });
const directory = await mkdtemp(join(out, `${actor}-`));
const revision = execFileSync("git", ["rev-parse", "HEAD"], { cwd: root, encoding: "utf8" }).trim();
const cliVersion = await actorVersion(actor);
const dirty = !!execFileSync("git", ["status", "--porcelain", "--untracked-files=normal"], { cwd: root, encoding: "utf8" }).trim();
const browser = await chromium.launch();
try {
  const results: (Awaited<ReturnType<typeof trial>> & { attempt: number })[] = [];
  for (let attempt = 1; attempt <= repetitions; attempt++) {
    for (const task of tasks) {
      const result = await trial(browser, bundle.outputFiles[0]!.text, task, actor, actor === "reference" ? "" : model, attempt);
      results.push({ ...result, attempt });
      await writeFile(
        join(directory, "report.json"),
        `${JSON.stringify({ actor, model: actor === "reference" ? null : model, cliVersion, nodeVersion: process.version, revision, dirty, callLimit, actorTimeoutMs, repetitions, summary: summarize(results), results }, null, 2)}\n`,
      );
      console.log(attempt, task, result.status, "issues" in result ? result.issues.join(" ") : result.reason);
      if (result.status !== "passed") process.exitCode = 1;
    }
  }
  console.log("Report:", join(directory, "report.json"));
} finally {
  await browser.close();
}

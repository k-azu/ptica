// Run from the repository root with pnpm mcp-eval --reference or pnpm mcp-eval --actor claude --model <model>.
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { isDeepStrictEqual, parseArgs } from "node:util";
import { ToolError } from "@ptica/host-tools";
import { build } from "esbuild";
import { type Browser, chromium } from "playwright";
import { startBridge } from "../../apps/vscode/src/bridge.ts";
import { type Actor, type ActorUsage, actorRequest, actorVersion, type Condition, instructionsFor, runActor, skillGuide } from "./actor.ts";
import { changeStages, gradeChange, gradeFirstTurn, type Interlude, isChangeTask } from "./changes.ts";
import { LANGUAGES, type Language } from "./language.ts";
import { overflowSeed } from "./overflow.ts";
import { type Call, protocolIssues, sentEdits, summarize } from "./results.ts";
import { tasks as allTasks, fixture, grade, humanNote, type Task } from "./tasks.ts";
import { asExpected, type Variant, variants } from "./variants.ts";
import { documentsFor } from "./workflows.ts";

const root = resolve(import.meta.dirname, "../..");
const callLimit = 24;
const actorTimeoutMs = 180_000;
const sha256 = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("hex");
async function trial(
  browser: Browser,
  bundle: string,
  task: Task,
  actor: Actor,
  model: string,
  attempt: number,
  condition: Condition,
  variant?: string,
) {
  const instructions = instructionsFor(condition.skill);
  const calls: Call[] = [];
  let actorStarted = 0;
  let firstCallMs: number | null = null;
  let firstPassingCall: number | null = null;
  let conflictCall: number | null = null;
  let humanEdited = false;
  let graderErrors = 0;
  // The turns of a task about the changes: what the user does after the first one, and what they ask next.
  const stage = isChangeTask(task) ? changeStages[task] : undefined;
  let turn = 1;
  let earlier: string | undefined;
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
    const others = await page.evaluate(() => window.mcpTrial.others());
    if (task === "repair-overflow") await page.evaluate((edits) => window.mcpTrial.seed(edits), overflowSeed);
    let baseline = await page.evaluate(() => window.mcpTrial.current());
    if (
      task === "repair-overflow" &&
      !(await page.evaluate((deck) => window.mcpTrial.visualIssues("repair-overflow", deck), baseline)).includes("summary: text-overflow")
    )
      throw new Error("The seeded text did not produce the required measured overflow.");
    /** What the documents lack at this point of the trial. */
    async function assess() {
      if (!isDeepStrictEqual(await page.evaluate(() => window.mcpTrial.others()), others)) return ["Another document was changed."];
      const deck = await page.evaluate(() => window.mcpTrial.current());
      // An exception while grading counts against the trial. Excluding it as an infrastructure error would raise the pass rate.
      try {
        if (isChangeTask(task)) {
          if (stage?.follow && turn === 1) return gradeFirstTurn(task, baseline, deck, condition.language);
          return gradeChange(task, {
            before: baseline,
            after: deck,
            language: condition.language,
            ...(earlier ? { earlier } : {}),
            changes: await page.evaluate(() => window.mcpTrial.changes()),
          });
        }
        const issues = grade(task, baseline, deck, condition.language);
        if (!issues.length && (task === "native-chart" || task === "template-briefing" || task === "repair-overflow"))
          issues.push(...(await page.evaluate(([task, deck]) => window.mcpTrial.visualIssues(task, deck), [task, deck] as const)));
        return issues;
      } catch (error) {
        graderErrors++;
        return [`The grader failed: ${error instanceof Error ? error.message.split("\n")[0] : String(error)}`];
      }
    }
    const definitions = await page.evaluate(() => window.mcpTrial.definitions());
    // Runs at different revisions are comparable when the model saw the same tools, prompt and documents.
    // The prompt covers every turn's request.
    const prompts = [{ instructions, request: actorRequest(task, false, condition.language) }];
    inputs = { definitions: sha256(definitions), prompt: sha256(prompts), fixture: sha256(workspace) };
    // Serialize simultaneous actor calls so the injected edit and call numbers have a defined order.
    let ready = Promise.resolve();
    let infrastructureError = false;
    async function dispatch(name: string, args: unknown) {
      if (calls.length >= callLimit) {
        controller.abort("call-limit");
        // The evaluation's own limit, which no shipped host raises, so it is not one of the tools' codes.
        throw new ToolError({ error: "Trial call limit exceeded.", code: "call-limit" });
      }
      firstCallMs ??= Math.round(performance.now() - actorStarted);
      const call: Call = { name };
      const sent = sentEdits(name, args);
      if (sent) {
        call.editItems = sent.edits.length;
        if (sent.continues) call.continues = true;
      }
      calls.push(call);
      if (task === "concurrent-notes" && !humanEdited && name === "edit_deck") {
        humanEdited = await page.evaluate(([input, note]) => window.mcpTrial.humanEdit(input, note), [args, humanNote] as const);
        if (humanEdited) baseline = await page.evaluate(() => window.mcpTrial.current());
      }
      const response = await page.evaluate(([n, a]) => window.mcpTrial.call(n, a), [name, args] as const);
      if (!response.ok) {
        const conflicts = Array.isArray(response.error.conflicts) && response.error.conflicts.length > 0;
        call.error = response.error.code ?? (conflicts ? "edit-conflict" : "tool-error");
        if (name === "edit_deck" && humanEdited && (conflicts || ["base-unavailable", "stale-version"].includes(call.error))) {
          if (conflictCall === null) call.event = "human-conflict";
          conflictCall ??= calls.length;
        }
        throw new ToolError(response.error);
      }
      const result = response.value;
      // Only record operation names after the production host has validated the request.
      if (sent)
        call.editTypes = sent.edits.map((e) =>
          e && typeof e === "object" && "type" in e && typeof e.type === "string" ? e.type : "shorthand",
        );
      if (name === "get_edit_schema") call.helpBytes = Buffer.byteLength(JSON.stringify(result));
      if (result && typeof result === "object" && "changeId" in result && typeof result.changeId === "string") {
        call.change = result.changeId;
        call.issues = [...(await assess()), ...protocolIssues(task, calls)];
        if (!call.issues.length && (!stage?.follow || turn === 2)) firstPassingCall ??= calls.length;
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
    const answers: string[] = [];
    const act = async (followUp: boolean) => {
      if (followUp) {
        prompts.push({ instructions, request: actorRequest(task, followUp, condition.language) });
        inputs!.prompt = sha256(prompts);
      }
      const result = await runActor(actor, model, task, dir, server, controller.signal, followUp, condition, variant);
      if (result.usage) usage.push(result.usage);
      answers.push(result.answer);
    };
    /** What the user does between two turns, which the next turn's actor only learns from read_deck. */
    async function interlude(between: Interlude, id: string) {
      if (between.kind === "edit") await page.evaluate((operations) => window.mcpTrial.edit(operations), between.operations);
      else await page.evaluate(([id, slideId]) => window.mcpTrial.takeBack(id, slideId), [id, between.slideId] as const);
    }
    let firstTurnIssues: string[] = [];
    actorStarted = performance.now();
    const deadline = setTimeout(() => controller.abort("timeout"), actorTimeoutMs);
    try {
      await act(false);
      await ready;
      if (stage?.follow && !controller.signal.aborted) {
        // The user goes on from a first change that does what they asked. Any other first turn ends the trial here.
        firstTurnIssues = await assess();
        earlier = (await page.evaluate(() => window.mcpTrial.changes())).at(-1)?.id;
        if (!firstTurnIssues.length && earlier) {
          if (stage.between) await interlude(stage.between, earlier);
          baseline = await page.evaluate(() => window.mcpTrial.current());
          turn = 2;
          await act(true);
        }
      }
    } catch (error) {
      if (!controller.signal.aborted) throw error;
    } finally {
      clearTimeout(deadline);
    }
    const actorElapsedMs = Math.round(performance.now() - actorStarted);
    await ready;
    if (infrastructureError) throw new Error("The evaluation host could not complete a tool call.");
    const issues = stage?.follow && turn === 1 ? [...firstTurnIssues, "The trial did not reach the second request."] : await assess();
    if (controller.signal.aborted)
      issues.push(controller.signal.reason === "timeout" ? "Actor time limit exceeded." : "MCP call limit exceeded.");
    issues.push(...protocolIssues(task, calls));
    return {
      task,
      status: issues.length ? "failed" : "passed",
      totalCalls: calls.length,
      actorElapsedMs,
      firstCallMs,
      unexpectedToolErrors: calls.filter((c) => c.error && c.event !== "human-conflict").length,
      graderErrors,
      answers,
      editItems: calls.reduce((total, c) => total + (c.editItems ?? 0), 0),
      continuedChanges: calls.filter((c) => c.continues).length,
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
    language: { type: "string" },
    skill: { type: "string" },
    concurrency: { type: "string" },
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
if (values.task && !allTasks.includes(values.task as Task)) throw new Error(`Unknown task. Choose ${allTasks.join(", ")}.`);
const repetitions = Number(values.repeat ?? "1");
if (!Number.isSafeInteger(repetitions) || repetitions < 1) throw new Error("--repeat must be a positive integer.");
const language = (values.language ?? process.env.PTICA_EVAL_LANGUAGE ?? "en") as Language;
if (!LANGUAGES.includes(language)) throw new Error(`--language must be one of ${LANGUAGES.join(", ")} (also PTICA_EVAL_LANGUAGE).`);
const skill = values.skill ?? process.env.PTICA_EVAL_SKILL ?? "on";
if (skill !== "on" && skill !== "off") throw new Error("--skill must be on or off (also PTICA_EVAL_SKILL).");
const condition: Condition = { language, skill: skill === "on" };
// Trials are independent, so several run at once. Hold the concurrency fixed across compared runs: it changes the load
// on the provider and on this machine.
const concurrency = Number(values.concurrency ?? process.env.PTICA_EVAL_CONCURRENCY ?? "4");
if (!Number.isSafeInteger(concurrency) || concurrency < 1)
  throw new Error("--concurrency must be a positive integer (also PTICA_EVAL_CONCURRENCY).");
const tasks = values.task ? [values.task as Task] : allTasks;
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
  type Result = Awaited<ReturnType<typeof trial>> & { attempt: number; variant?: string; expected?: Variant["expect"] };
  const results: Result[] = [];
  // The reference also runs each task's other solutions and mistakes after its main solution.
  const runs = tasks.flatMap((task) => [undefined, ...(actor === "reference" ? variants[task] : [])].map((variant) => ({ task, variant })));
  const jobs = Array.from({ length: repetitions }, (_, i) => runs.map((run) => ({ ...run, attempt: i + 1 }))).flat();
  const order = (r: { task: Task; attempt: number; variant?: string }) =>
    (r.attempt - 1) * runs.length + runs.findIndex((run) => run.task === r.task && run.variant?.name === r.variant);
  // Write the report after each trial, so that an interrupted run keeps what it measured.
  let writing = Promise.resolve();
  const report = () => {
    results.sort((a, b) => order(a) - order(b));
    const body = {
      actor,
      model: actor === "reference" ? null : model,
      cliVersion,
      nodeVersion: process.version,
      revision,
      dirty,
      language: condition.language,
      skill: actor === "reference" ? null : condition.skill,
      skillSha256: actor === "reference" || !condition.skill ? null : sha256(skillGuide),
      concurrency,
      callLimit,
      actorTimeoutMs,
      repetitions,
      // Variants are checks of the graders, not measurements of the actor.
      summary: summarize(results.filter((r) => !r.variant)),
      results,
    };
    const text = `${JSON.stringify(body, null, 2)}\n`;
    writing = writing.then(() => writeFile(join(directory, "report.json"), text));
    return writing;
  };
  const runner: Actor = actor;
  async function worker() {
    for (let job = jobs.shift(); job; job = jobs.shift()) {
      const { task, attempt, variant } = job;
      const result = await trial(
        browser,
        bundle.outputFiles[0]!.text,
        task,
        runner,
        runner === "reference" ? "" : model,
        attempt,
        condition,
        variant?.name,
      );
      const met = asExpected(result, variant);
      results.push({ ...result, attempt, ...(variant ? { variant: variant.name, expected: variant.expect, asExpected: met } : {}) });
      await report();
      const detail = "issues" in result ? result.issues.join(" ") : result.reason;
      console.log(
        attempt,
        variant ? `${task}/${variant.name}` : task,
        result.status,
        variant && met ? `(expected ${variant.expect})` : detail,
      );
      if (!met) process.exitCode = 1;
    }
  }
  await Promise.all(Array.from({ length: Math.min(concurrency, jobs.length) }, worker));
  console.log("Report:", join(directory, "report.json"));
} finally {
  await browser.close();
}

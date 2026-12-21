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
import { LANGUAGES, type Language } from "./language.ts";
import { overflowSeed } from "./overflow.ts";
import { gradeFirstProposal, gradeProposal, type Interlude, isProposalTask, proposalStages } from "./proposals.ts";
import { type Call, protocolIssues, reviewProposal, summarize } from "./results.ts";
import { tasks as allTasks, fixture, grade, humanNote, reportedProposal, type Task } from "./tasks.ts";
import { asExpected, type Variant, variants } from "./variants.ts";
import { documentsFor, gradeApproval } from "./workflows.ts";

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
  // The turns of a task that measures the proposal rules: what the first turn must leave, what the user then decides.
  const stage = isProposalTask(task) ? proposalStages[task] : undefined;
  let turn = 1;
  let earlier: string | undefined;
  let answered = "";
  /** What the user's scripted decision refused, such as a proposal whose parts they cannot choose between. */
  const decisionIssues: string[] = [];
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
        if (task === "after-approval" && !approved) return gradeApproval(baseline, deck, condition.language);
        if (isProposalTask(task)) {
          if (stage?.first && turn === 1) return gradeFirstProposal(task, baseline, deck, condition.language);
          // Mid-trial the actor has not answered yet, so a rule about the answer is settled by the final assessment.
          return gradeProposal(task, {
            before: baseline,
            language: condition.language,
            reviewed: id,
            ...(earlier ? { earlier } : {}),
            pending: await page.evaluate(() => window.mcpTrial.views()),
            outcomes: await page.evaluate(() => window.mcpTrial.outcomes()),
            answer: answered,
          });
        }
        const issues = grade(task, baseline, deck, condition.language);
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
    const prompts = [{ instructions, request: actorRequest(task, draft ? { draft } : {}, condition.language) }];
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
        if ((task === "after-approval" && !approved) || (stage?.follow && turn === 1)) return result;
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
    const answers: string[] = [];
    const act = async (context: { approved?: string; draft?: string; follow?: string }) => {
      if (context.approved || context.follow) {
        prompts.push({ instructions, request: actorRequest(task, context, condition.language) });
        inputs!.prompt = sha256(prompts);
      }
      const result = await runActor(actor, model, task, dir, server, controller.signal, context, condition, variant);
      if (result.usage) usage.push(result.usage);
      answers.push(result.answer);
      answered = result.answer;
      return result.answer;
    };
    /** The user's decision between two turns, which the next turn's actor only learns from read_deck. */
    async function decide(between: Interlude, id: string): Promise<string[]> {
      if (between.kind === "accept-units") {
        const comment = between.comment[condition.language];
        return page.evaluate(([id, units, comment]) => window.mcpTrial.acceptUnits(id as string, units as string[], comment as string), [
          id,
          between.units,
          comment,
        ] as const);
      }
      const other = await page.evaluate(([edits, label]) => window.mcpTrial.seed(edits, label), [between.edits, between.label] as const);
      await page.evaluate((id) => window.mcpTrial.accept(id), other);
      // The task only measures anything if the accepted proposal left the actor's own one needing a rebuild.
      const stale = (await page.evaluate(() => window.mcpTrial.views())).find((view) => view.id === id);
      return stale?.variants.every((v) => !v.preview) ? [] : ["The accepted proposal left the earlier one applying as it was."];
    }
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
      if (stage?.follow && !controller.signal.aborted) {
        const pending = await page.evaluate(() => window.mcpTrial.pending());
        const id = reviewProposal(pending, answer);
        const call = calls.find((c) => c.proposal === id && id !== undefined);
        // The user decides on a first proposal that answers the request. Any other first turn ends the trial here.
        if (id && call && call.issues?.length === 0 && isDeepStrictEqual(await page.evaluate(() => window.mcpTrial.all()), committed)) {
          const refused = stage.between ? await decide(stage.between, id) : [];
          if (refused.length) decisionIssues.push(...refused);
          else {
            earlier = id;
            turn = 2;
            call.event = "decided";
            baseline = await page.evaluate(() => window.mcpTrial.current());
            committed = await page.evaluate(() => window.mcpTrial.all());
            answer = await act({ follow: id });
          }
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
    issues.push(...decisionIssues);
    if (stage?.follow && turn === 1) issues.push("The trial did not reach the second request.");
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
      answers,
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

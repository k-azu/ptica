import { execFileSync } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { cpus, platform, release, totalmem } from "node:os";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { build } from "esbuild";
import { chromium } from "playwright";
import { DATA, load, manifest, ROOT } from "./fixtures.ts";
import type { ImportPage } from "./import-page.ts";
import { distribution } from "./metrics.ts";
import { assertPerfEnvironment } from "./perf-environment.ts";
import { probe } from "./probe.ts";

const { values } = parseArgs({
  options: {
    samples: { type: "string", default: "30" },
    runtime: { type: "string", default: "browser" },
    fixture: { type: "string", multiple: true },
    assert: { type: "boolean" },
    environment: { type: "string" },
    profile: { type: "boolean" },
    trace: { type: "boolean" },
    out: { type: "string" },
  },
});
if (values.assert && !values.environment) throw new Error("--assertには--environmentで基準環境を指定してください");
const samples = Number(values.samples);
if (!Number.isSafeInteger(samples) || samples < 1 || samples > 1000) throw new Error("samplesは1〜1000です");
if (values.runtime !== "browser" && values.runtime !== "node") throw new Error("runtimeはnodeまたはbrowserです");
if (values.assert && samples < 30) throw new Error("合否判定は30回以上です");
if ((values.profile || values.trace) && (values.assert || values.runtime !== "browser"))
  throw new Error("プロファイルとトレースはブラウザの原因調査専用です。合否判定とは分けてください");
const ids = values.fixture ?? ["shared-20", "unique-20", "shared-100", "unique-100"];
const fixtures = (await manifest("all")).filter((f) => ids.includes(f.id));
if (fixtures.length !== new Set(ids).size) throw new Error("未知の資料IDです");
const browser =
  values.runtime === "browser"
    ? await chromium.launch({ env: { ...process.env, FONTCONFIG_FILE: resolve(ROOT, "tools/visual/fonts.conf") } })
    : undefined;
const version = async (name: string) => JSON.parse(await readFile(resolve(ROOT, "node_modules", name, "package.json"), "utf8")).version;
const environment = {
  cpu: cpus()[0]?.model ?? "不明",
  arch: process.arch,
  platform: platform(),
  release: release(),
  ramMiB: Math.round(totalmem() / 1024 / 1024),
  node: process.version,
  browser: browser?.version() ?? null,
  versions: { fflate: await version("fflate"), fastXmlParser: await version("fast-xml-parser"), saxes: await version("saxes") },
};
const bundles = browser
  ? await build({
      entryPoints: ["tools/import-pptx/import-page.ts", "tools/import-pptx/import-worker.ts"],
      outdir: "out/import-pptx/browser",
      write: false,
      bundle: true,
      platform: "browser",
      format: "esm",
      logLevel: "error",
      plugins: values.trace
        ? [
            {
              name: "initialization-trace",
              setup(build) {
                build.onLoad({ filter: /packages\/core\/src\/initialize\.ts$/ }, async ({ path }) => {
                  let contents = await readFile(path, "utf8");
                  for (const name of ["copyJson", "freezeSnapshot", "normalizeDeck"])
                    contents = contents.replace(new RegExp(`\\b${name}\\b`), `${name} as raw_${name}`);
                  contents = contents.replace("function checkSlide(", "function raw_checkSlide(");
                  contents += `\nconst measured = (name, fn, value) => {
              const start = performance.now();
              try { return fn(value); }
              finally { performance.measure('init:' + name, { start, end: performance.now() }); }
            };\n`;
                  for (const name of ["copyJson", "freezeSnapshot", "normalizeDeck", "checkSlide"])
                    contents += `const ${name} = (value) => measured('${name}', raw_${name}, value);\n`;
                  return { contents, loader: "ts" };
                });
              },
            },
          ]
        : [],
    })
  : undefined;
type Measurement = Partial<Awaited<ReturnType<ImportPage["run"]>>> & {
  ms?: number;
  slides: number;
  assets: number;
  diagnostics: unknown[];
};
interface Trial {
  cold: Measurement;
  warm: Measurement;
  peakRssMiB: number | null;
}
const reports = [];
let failed = false;
try {
  if (values.assert) {
    await assertPerfEnvironment(values.environment, values.runtime, environment);
  }
  for (const fixture of fixtures) {
    const bytes = await load(fixture);
    const expected = probe(bytes).inventory!;
    const trials: Trial[] = [];
    for (let i = 0; i < samples; i++) {
      if (browser) {
        const context = await browser.newContext({ viewport: { width: 1280, height: 800 } });
        try {
          const page = await context.newPage();
          await page.route("http://cupptx.local/**", (route) => {
            const path = new URL(route.request().url()).pathname;
            if (path === "/fixture.pptx") return route.fulfill({ contentType: "application/octet-stream", body: Buffer.from(bytes) });
            const bundle = bundles!.outputFiles.find((f) => f.path.endsWith(path));
            if (bundle) return route.fulfill({ contentType: "text/javascript", body: bundle.text });
            return route.fulfill({
              contentType: "text/html",
              body: '<!doctype html><meta charset="utf-8"><style>body{margin:0}</style><script type="module" src="/import-page.js"></script>',
            });
          });
          await page.goto("http://cupptx.local/");
          await page.waitForFunction(() => "importTest" in window);
          const profiler = values.profile || values.trace ? await context.newCDPSession(page) : undefined;
          const events: unknown[] = [];
          if (values.trace) {
            profiler!.on("Tracing.dataCollected", ({ value }) => events.push(...value));
            await profiler!.send("Tracing.start", { categories: "devtools.timeline,v8,blink.user_timing", transferMode: "ReportEvents" });
          }
          if (values.profile) {
            await profiler!.send("Profiler.enable");
            await profiler!.send("Profiler.start");
          }
          trials.push(
            await page.evaluate(async (trace) => {
              const api = (window as unknown as { importTest: ImportPage }).importTest;
              const bytes = new Uint8Array(await (await fetch("/fixture.pptx")).arrayBuffer());
              const warmBytes = bytes.slice();
              const cold = await api.run(bytes, { trace }),
                warm = await api.run(warmBytes, { trace });
              return { cold, warm, peakRssMiB: null };
            }, values.trace ?? false),
          );
          if (values.trace) {
            const complete = new Promise<void>((resolve) => profiler!.once("Tracing.tracingComplete", () => resolve()));
            await profiler!.send("Tracing.end");
            await complete;
            const trial = trials.at(-1)!;
            if (i === 0 || Math.max(trial.cold.maxLongTaskMs ?? 0, trial.warm.maxLongTaskMs ?? 0) > 50) {
              const directory = resolve(ROOT, "out/import-pptx/profiles");
              await mkdir(directory, { recursive: true });
              await writeFile(resolve(directory, `${fixture.id}-${i}.trace.json`), JSON.stringify({ traceEvents: events }));
              console.log(`${fixture.id}: 試行${i + 1}のトレースを保存しました`);
            }
          }
          if (values.profile) {
            const { profile } = await profiler!.send("Profiler.stop");
            const trial = trials.at(-1)!;
            if (Math.max(trial.cold.maxLongTaskMs ?? 0, trial.warm.maxLongTaskMs ?? 0) > 50) {
              const directory = resolve(ROOT, "out/import-pptx/profiles");
              await mkdir(directory, { recursive: true });
              await writeFile(resolve(directory, `${fixture.id}-${i}.cpuprofile`), JSON.stringify(profile));
              console.log(`${fixture.id}: 試行${i + 1}のCPUプロファイルを保存しました`);
            }
          }
        } finally {
          await context.close();
        }
      } else {
        trials.push(
          JSON.parse(
            execFileSync(
              process.execPath,
              [fileURLToPath(new URL("import-sample.ts", import.meta.url)), resolve(DATA, `${fixture.id}.pptx`)],
              { encoding: "utf8", timeout: 60000 },
            ),
          ),
        );
      }
    }
    const stats = (phase: "cold" | "warm") =>
      Object.fromEntries(
        Object.entries(trials[0]![phase])
          .filter(([, v]) => typeof v === "number")
          .map(([key]) => [key, distribution(trials.map((t) => t[phase][key as keyof Measurement] as number))]),
      );
    for (const trial of trials)
      for (const phase of ["cold", "warm"] as const) {
        if (
          trial[phase].slides !== fixture.expected.slides ||
          trial[phase].assets !== fixture.media.parts ||
          trial[phase].diagnostics.length
        )
          throw new Error(`${fixture.id}: 完全変換の内容・診断が期待値と一致しません`);
        if (browser && trial[phase].characters !== expected.characters) throw new Error(`${fixture.id}: 本文の欠落があります`);
      }
    const cold = stats("cold"),
      warm = stats("warm"),
      large = (fixture.expected.slides ?? 0) > 20;
    const peakRssMiB = browser ? null : Math.max(...trials.map((t) => t.peakRssMiB!));
    const budget = { convertMs: large ? 2000 : 500, readyMs: large ? 3000 : 1000, maxLongTaskMs: 50, peakRssMiB: large ? 512 : 256 };
    const issues = [];
    for (const phase of [cold, warm]) {
      if (phase[browser ? "convertMs" : "ms"]!.p95 > budget.convertMs) issues.push("変換時間");
      if (browser && phase.readyMs!.p95 > budget.readyMs) issues.push("編集開始時間");
      if (browser && phase.maxLongTaskMs!.max > budget.maxLongTaskMs) issues.push("50ms超のメインスレッド処理");
    }
    if (peakRssMiB !== null && peakRssMiB > budget.peakRssMiB) issues.push("最大RSS");
    if (issues.length) failed = true;
    const status = values.assert
      ? issues.length
        ? `未達: ${[...new Set(issues)].join("・")}`
        : browser
          ? "時間合格・ブラウザメモリ未検証"
          : "時間・RSS合格"
      : "測定のみ";
    reports.push({ id: fixture.id, sha256: fixture.sha256, samples, budget, cold, warm, peakRssMiB, status, trials });
    console.log(
      `${fixture.id}: 初回変換p95=${cold[browser ? "convertMs" : "ms"]!.p95.toFixed(1)}ms${browser ? ` 編集開始=${cold.readyMs!.p95.toFixed(1)}ms 最長task=${Math.max(cold.maxLongTaskMs!.max, warm.maxLongTaskMs!.max).toFixed(1)}ms` : ""} ${status}`,
    );
  }
  const output = resolve(ROOT, values.out ?? `out/import-pptx/perf-import-${values.runtime}.json`);
  await mkdir(dirname(output), { recursive: true });
  await writeFile(
    output,
    `${JSON.stringify(
      {
        stage: "P2",
        profiling: values.profile ?? false,
        tracing: values.trace ?? false,
        environment,
        scope: browser
          ? "入力取得後からWorker起動・転送・変換・Core検証・Editor初期化・最初のスライドの画像復号とフォント準備・描画まで。計測ページの事前ロードとファイル読込は除外。再実行でもWorkerは新規。"
          : "新規Nodeプロセスで初回と2回目。入力読込・モジュールロード・プロセス起動は除外。画像の展開とCore検証を含む。",
        unmeasured: browser ? ["ブラウザのピークメモリ", "実アプリ全体のUI初期化"] : ["描画・編集開始時間"],
        reports,
      },
      null,
      2,
    )}\n`,
  );
  if (values.assert && failed) process.exitCode = 1;
} finally {
  await browser?.close();
}

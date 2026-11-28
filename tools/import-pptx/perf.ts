import { execFileSync } from "node:child_process";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { cpus, platform, release, totalmem } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { build } from "esbuild";
import { type Browser, chromium } from "playwright";
import { DATA, hash, load, manifest, ROOT, verifyInventory } from "./fixtures.ts";
import { assertBudget, distribution } from "./metrics.ts";
import { assertPerfEnvironment } from "./perf-environment.ts";
import { MODES, type Mode, probe } from "./probe.ts";

const { values } = parseArgs({
  options: {
    samples: { type: "string", default: "30" },
    runtime: { type: "string", default: "node" },
    fixture: { type: "string", multiple: true },
    mode: { type: "string", multiple: true },
    assert: { type: "boolean" },
    environment: { type: "string" },
    out: { type: "string" },
  },
});
if (values.assert && !values.environment) throw new Error("--assertには--environmentで基準環境を指定してください");
const samples = Number(values.samples);
if (!Number.isSafeInteger(samples) || samples < 1 || samples > 1000) throw new Error("samplesは1〜1000の整数で指定してください");
if (values.runtime !== "node" && values.runtime !== "browser") throw new Error("runtimeはnodeまたはbrowserです");
const modes = values.mode ?? [...MODES];
const packageOnly = modes.length === 1 && modes[0] === "package";
if (modes.some((mode) => !MODES.includes(mode as Mode))) throw new Error("未知の測定方式です");
const allFixtures = await manifest();
if (values.fixture?.some((id) => !allFixtures.some((fixture) => fixture.id === id))) throw new Error("未知の資料IDです");
const fixtures = allFixtures.filter((fixture) => !values.fixture || values.fixture.includes(fixture.id));
const reports = [];
let browser: Browser | undefined;
let bundle: string | undefined;
if (values.runtime === "browser") {
  const built = await build({
    entryPoints: [fileURLToPath(new URL("probe.ts", import.meta.url))],
    bundle: true,
    platform: "browser",
    format: "iife",
    globalName: "p0",
    write: false,
    logLevel: "error",
  });
  bundle = built.outputFiles[0]!.text;
  browser = await chromium.launch();
}
const version = async (name: string): Promise<string> =>
  JSON.parse(await readFile(resolve(ROOT, "node_modules", name, "package.json"), "utf8")).version;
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
interface Sample {
  cold: ReturnType<typeof probe>["timing"];
  warm: ReturnType<typeof probe>["timing"];
  baselineRssMiB: number | null;
  peakRssMiB: number | null;
}
let failed = false;
try {
  if (values.assert) {
    await assertPerfEnvironment(values.environment, values.runtime, environment);
    if (samples < 30 || (!modes.includes("xml-saxes") && !modes.includes("package")))
      throw new Error("合否判定には30回以上とxml-saxesまたはpackageの測定が必要です");
  }
  for (const fixture of fixtures) {
    const bytes = await load(fixture);
    const expected = probe(bytes);
    verifyInventory(fixture, expected.inventory!);
    for (const mode of modes as Mode[]) {
      // 異なる候補が同じ内容を読んだことを、時間の測定とは別に確かめる。
      const candidate = probe(bytes, mode);
      if (mode === "package")
        verifyInventory({ ...fixture, expected: { ...fixture.expected, ...fixture.packageExpected } }, candidate.inventory!);
      else if (mode !== "xml-compact") verifyInventory({ ...fixture, expected: expected.inventory! }, candidate.inventory!);
      const trials: Sample[] = [];
      for (let i = 0; i < samples; i++) {
        if (browser) {
          const context = await browser.newContext();
          try {
            const page = await context.newPage();
            await page.route("http://cupptx.local/**", (route) => {
              const path = new URL(route.request().url()).pathname;
              if (path === "/fixture.pptx") return route.fulfill({ contentType: "application/octet-stream", body: Buffer.from(bytes) });
              if (path === "/probe.js") return route.fulfill({ contentType: "text/javascript", body: bundle! });
              return route.fulfill({ contentType: "text/html", body: '<!doctype html><script src="/probe.js"></script>' });
            });
            await page.goto("http://cupptx.local/");
            trials.push(
              await page.evaluate(
                async ({ mode, expectedInventory }) => {
                  const input = new Uint8Array(await (await fetch("/fixture.pptx")).arrayBuffer());
                  const api = (window as unknown as { p0: { probe: typeof probe } }).p0;
                  const cold = api.probe(input, mode);
                  const warm = api.probe(input, mode);
                  if (JSON.stringify(cold.inventory) !== JSON.stringify(warm.inventory))
                    throw new Error("ブラウザの初回と再実行が一致しません");
                  if (JSON.stringify(cold.inventory) !== JSON.stringify(expectedInventory))
                    throw new Error("Nodeとブラウザの読み取り結果が一致しません");
                  return { cold: cold.timing, warm: warm.timing, baselineRssMiB: null, peakRssMiB: null };
                },
                { mode, expectedInventory: candidate.inventory },
              ),
            );
          } finally {
            await context.close();
          }
        } else {
          const output = execFileSync(
            process.execPath,
            [fileURLToPath(new URL("sample.ts", import.meta.url)), resolve(DATA, `${fixture.id}.pptx`), mode],
            { encoding: "utf8", timeout: 60000 },
          );
          trials.push(JSON.parse(output) as Sample);
        }
      }
      const stats = (phase: "cold" | "warm") =>
        Object.fromEntries(
          (Object.keys(trials[0]![phase]) as (keyof Sample["cold"])[]).map((key) => [
            key,
            distribution(trials.map((trial) => trial[phase][key]!)),
          ]),
        );
      const cold = stats("cold"),
        warm = stats("warm");
      const peakRssMiB = browser ? null : Math.max(...trials.map((trial) => trial.peakRssMiB!));
      let status = mode === "xml-compact" ? "順序を失うため不採用" : "比較候補";
      if ((mode === "xml-saxes" || mode === "package") && values.assert) {
        try {
          assertBudget(samples, cold.totalMs!.p95, warm.totalMs!.p95, fixture.budget.readMs, peakRssMiB, fixture.budget.peakRssMiB);
          status = `${mode === "package" ? "P1" : "P0"}${browser ? "時間のみ合格・メモリ未検証" : "時間・RSS合格"}`;
        } catch (error) {
          status = (error as Error).message;
          failed = true;
        }
      }
      reports.push({
        id: fixture.id,
        sha256: fixture.sha256,
        mode,
        samples,
        compressedBytes: bytes.length,
        archive: candidate.archive,
        inventory: candidate.inventory,
        cold,
        warm,
        peakRssMiB,
        status,
        ...(candidate.packageStats ? { packageStats: candidate.packageStats } : {}),
        trials,
      });
      console.log(`${fixture.id} ${mode}: 初回p95=${cold.totalMs!.p95.toFixed(1)}ms 再実行p95=${warm.totalMs!.p95.toFixed(1)}ms ${status}`);
    }
  }
  const output = resolve(ROOT, values.out ?? `out/import-pptx/perf-${packageOnly ? "package-" : ""}${values.runtime}.json`);
  await mkdir(resolve(output, ".."), { recursive: true });
  await writeFile(
    output,
    `${JSON.stringify(
      {
        stage: packageOnly ? "P1" : "P0（package方式はP1）",
        environment,
        environmentHash: hash(JSON.stringify(environment)),
        scope: packageOnly
          ? "P1の索引・実展開量とCRCの検査・必要部品の解決・互換分岐・内容集計。起動と入力読込は含めない。"
          : "入力バイト列からZIP展開・XML解析・部品内の内容集計まで。package方式はP1の検査と参照解決を含む。モジュール読込・プロセス起動・入力読込は時間に含めない。",
        coldDefinition: browser ? "新規BrowserContextの初回呼出し" : "新規Nodeプロセスの初回呼出し",
        unmeasured: [
          ...(!packageOnly ? ["関連ファイルの到達性（package方式は検証済み）"] : []),
          "継承解決",
          "Core変換・検証",
          "画像寸法・復号",
          "Editor初期化",
          "描画",
          "編集開始までの総時間",
          ...(browser ? ["ピークメモリ"] : []),
        ],
        fullImportStatus: "この測定には含めない。import-pptx-convert-perfを参照",
        reports,
      },
      null,
      2,
    )}\n`,
  );
  console.log(`結果: ${output}`);
  if (failed) process.exitCode = 1;
} finally {
  await browser?.close();
}

import { execFileSync, spawnSync } from "node:child_process";
import { closeSync, openSync } from "node:fs";
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { parseArgs } from "node:util";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { loadDocument } from "../../packages/document/src/index.ts";
import { importPptx } from "../../packages/extension-office/src/pptx.ts";
import { fontEnvironment, fontEvidence, hash } from "../visual/environment.ts";
import { sourceInventory } from "../visual/source-inventory.ts";
import { type PublicPair, publicPairPages, selectPublicPairPages } from "./public-pairs.ts";

const root = fileURLToPath(new URL("../../", import.meta.url));
const { values } = parseArgs({
  options: { source: { type: "string" }, out: { type: "string" }, id: { type: "string" }, fetch: { type: "boolean" } },
});
const source = resolve(values.source ?? resolve(root, "out/public-pairs/source"));
const output = resolve(values.out ?? resolve(root, "out/public-pairs/current"));
const manifestBytes = await readFile(new URL("fixtures/public-pairs.json", import.meta.url));
const manifest = JSON.parse(manifestBytes.toString()) as { fixtures: PublicPair[] };
const pairs = manifest.fixtures.filter((p) => !values.id || p.id === values.id);
if (!pairs.length) throw new Error("指定した公開資料がありません");
await mkdir(output, { recursive: true });
await mkdir(source, { recursive: true });
const revision = execFileSync("git", ["rev-parse", "HEAD"], { cwd: root, encoding: "utf8" }).trim();
const patchPath = resolve(output, "source.patch");
const patchFile = openSync(patchPath, "w");
try {
  execFileSync("git", ["diff", "HEAD"], { cwd: root, stdio: ["ignore", patchFile, "pipe"] });
} finally {
  closeSync(patchFile);
}
const diff = await readFile(patchPath);
const sourceFiles = sourceInventory(root);
const sourceHashes = Object.fromEntries(
  await Promise.all(sourceFiles.map(async (file) => [file, hash(await readFile(resolve(root, file)))])),
);
await writeFile(resolve(output, "source-files.json"), `${JSON.stringify(sourceHashes, null, 2)}\n`);

const results: Record<string, unknown>[] = [];
for (const pair of pairs) {
  const directory = resolve(output, pair.id);
  await mkdir(directory, { recursive: true });
  // 入力確認で止まった場合にも、以前の成功レポートを今回の結果として残さない。
  await rm(resolve(directory, "report.json"), { force: true });
  await rm(resolve(directory, "report.html"), { force: true });
  let stage = "source";
  const result: Record<string, unknown> = { id: pair.id, pair, imported: false, completed: false, passed: false };
  try {
    for (const asset of [pair.pptx, pair.pdf]) {
      const path = resolve(source, asset.file);
      if (values.fetch) {
        const response = await fetch(asset.url);
        if (!response.ok) throw new Error(`資料取得に失敗しました: ${response.status} ${asset.url}`);
        const bytes = new Uint8Array(await response.arrayBuffer());
        if (hash(bytes) !== asset.sha256) throw new Error(`取得した資料のハッシュが一致しません: ${asset.file}`);
        await writeFile(path, bytes);
      }
      if (hash(await readFile(path)) !== asset.sha256) throw new Error(`資料のハッシュが一致しません: ${asset.file}`);
    }
    stage = "page-mapping";
    const bytes = await readFile(resolve(source, pair.pptx.file));
    const pages = publicPairPages(bytes, pair);
    const loading = getDocument({ data: new Uint8Array(await readFile(resolve(source, pair.pdf.file))) });
    const pdf = await loading.promise;
    try {
      const metadata = await pdf.getMetadata();
      const info = metadata.info as Record<string, unknown>;
      result.pdfInfo = info;
      if (pdf.numPages !== pair.pages || info.Producer !== pair.producer)
        throw new Error("PDFの枚数または生成元が資料の記録と一致しません");
    } finally {
      await loading.destroy();
    }
    result.pageMap = pages.map((slide, i) => ({ slide, pdfPage: i + 1 }));
    stage = "import";
    const imported = importPptx(bytes);
    result.imported = true;
    result.diagnostics = imported.diagnostics;
    stage = "table-layout";
    const preparedPath = resolve(directory, "imported.ptica");
    const preparation = spawnSync(
      process.execPath,
      [resolve(root, "tests/import-pptx/prepare-layout.ts"), resolve(source, pair.pptx.file), preparedPath],
      { cwd: root, encoding: "utf8", timeout: 600000, maxBuffer: 32 * 1024 * 1024 },
    );
    await writeFile(resolve(directory, "prepare-layout.log"), `${preparation.stdout ?? ""}\n${preparation.stderr ?? ""}`);
    if (preparation.error) throw preparation.error;
    if (preparation.status !== 0) throw new Error(`表の寸法確定が失敗しました: ${preparation.status}`);
    result.tableLayout = JSON.parse(await readFile(`${preparedPath}.json`, "utf8"));
    const prepared = loadDocument(new Uint8Array(await readFile(preparedPath)));
    const deck = selectPublicPairPages(prepared.deck, pages);
    const fonts = fontEnvironment(deck, resolve(root, "tests/visual/fonts.conf"));
    result.fonts = fonts;
    const evidence = fontEvidence(deck, fonts);
    result.fontEvidence = evidence;
    const activeSubstitutions = evidence.filter((f) => f.active && !f.available);
    result.activeFontSubstitutions = activeSubstitutions;
    result.fontSubstitutions = fonts.filter(
      (f) => "error" in f || !f.family?.split(",").some((n) => n.trim().toLowerCase() === f.requested.toLowerCase()),
    );
    const modulePath = resolve(directory, "deck.ts");
    await writeFile(
      modulePath,
      `import { readFileSync } from "node:fs";\nimport { loadDocument } from ${JSON.stringify(pathToFileURL(resolve(root, "packages/document/src/index.ts")).href)};\nimport { selectPublicPairPages } from ${JSON.stringify(pathToFileURL(resolve(root, "tests/import-pptx/public-pairs.ts")).href)};\nconst imported = loadDocument(new Uint8Array(readFileSync(${JSON.stringify(preparedPath)})));\nexport const deck = selectPublicPairPages(imported.deck, ${JSON.stringify(pages)});\nexport const images = imported.images;\n`,
    );
    stage = "compare";
    const processResult = spawnSync(
      process.execPath,
      [resolve(root, "tests/visual/run.ts"), "compare", modulePath, resolve(source, pair.pdf.file), directory, "--reference", "pdf"],
      { cwd: root, encoding: "utf8", timeout: 600000, maxBuffer: 32 * 1024 * 1024 },
    );
    await writeFile(resolve(directory, "compare.log"), `${processResult.stdout ?? ""}\n${processResult.stderr ?? ""}`);
    result.exitCode = processResult.status;
    if (processResult.error) throw processResult.error;
    const report = JSON.parse(await readFile(resolve(directory, "report.json"), "utf8"));
    if (!Array.isArray(report.slides))
      throw new Error(`PDF comparison did not complete: ${(report.issues ?? ["see compare.log"]).join(", ")}`);
    if (report.kind !== "pdf-print-layout" || report.metadata?.referenceSha256 !== pair.pdf.sha256)
      throw new Error("The comparison report does not identify the pinned publisher PDF.");
    result.completed = report.slides.length === pair.pages;
    result.passed = result.completed && report.passed && processResult.status === 0 && activeSubstitutions.length === 0;
    result.visualPassed = report.visualMatch;
    result.verdict = report.verdict;
    result.metrics = report.metrics;
    const boxes = report.slides.flatMap(
      (s: { slideId: string; boxes: { elementId: string; passed: boolean; measurementIssues: string[]; differences: string[] }[] }) =>
        s.boxes.map((b) => {
          const fonts = activeSubstitutions
            .filter((f) => f.usedBy.some((u) => u.slideId === s.slideId && u.elementId === b.elementId))
            .map((f) => f.requested);
          return {
            slideId: s.slideId,
            elementId: b.elementId,
            passed: b.passed,
            fonts,
            measurementIssues: b.measurementIssues,
            differences: b.differences,
          };
        }),
    );
    result.textEvidence = {
      total: boxes.length,
      fontAffected: boxes.filter((b: { fonts: string[] }) => b.fonts.length).length,
      measurementLimited: boxes.filter((b: { measurementIssues: string[] }) => b.measurementIssues.length).length,
      comparable: boxes.filter((b: { fonts: string[]; measurementIssues: string[] }) => !b.fonts.length && !b.measurementIssues.length)
        .length,
      boxes,
    };
    result.slides = report.slides?.map((s: { index: number; diffRatio: number; passed: boolean; checks: unknown }) => ({
      ...s,
      boxes: undefined,
      regions: undefined,
    }));
    result.issues = report.issues;
  } catch (error) {
    result.error = String(error);
    result.failedStage = stage;
  }
  await writeFile(resolve(directory, "result.json"), `${JSON.stringify(result, null, 2)}\n`);
  results.push(result);
  await writeFile(
    resolve(output, "summary.json"),
    `${JSON.stringify({ revision, sourcePatchSha256: hash(diff), manifestSha256: hash(manifestBytes), measuredAt: new Date().toISOString(), scope: "公開PPTXの取り込みとWeb描画。再出力PPTXのPowerPoint描画は未測定", results }, null, 2)}\n`,
  );
  console.log(`${pair.id}: ${result.error ?? (result.passed ? "合格" : "不合格（詳細はresult.json）")}`);
}
process.exitCode = results.every((r) => r.passed) ? 0 : 1;

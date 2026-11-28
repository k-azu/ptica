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
import { verifyPublishedImport, verifyRoundTrip } from "./conversion-check.ts";
import { catalog, catalogPath, externalCache, readAsset, selectExternal } from "./external.ts";
import { publicPairPages, selectPublicPairPages } from "./public-pairs.ts";

const root = fileURLToPath(new URL("../../", import.meta.url));
const { values } = parseArgs({
  options: {
    compare: { type: "string" },
    tier: { type: "string" },
    list: { type: "boolean" },
    source: { type: "string" },
    out: { type: "string" },
    id: { type: "string" },
    fetch: { type: "boolean" },
  },
});
const source = resolve(values.source ?? externalCache);
const comparison = values.compare ?? "import";
const output = resolve(values.out ?? resolve(root, "out/import-pptx/results", comparison));
const manifestBytes = await readFile(catalogPath);
const entries = selectExternal(await catalog(), values.tier ?? (values.list ? "all" : undefined), values.id, comparison);
if (values.list) {
  for (const entry of entries)
    console.log([entry.id, entry.tier, entry.slides, entry.publisher ? "import,desktop,pdf" : "import,desktop", entry.title].join("\t"));
  process.exit(0);
}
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
for (const entry of entries) {
  const directory = resolve(output, entry.id);
  await mkdir(directory, { recursive: true });
  // A failed input check must not leave an earlier visual pass for this selection.
  await rm(resolve(directory, "report.json"), { force: true });
  await rm(resolve(directory, "report.html"), { force: true });
  let stage = "source";
  const result: Record<string, unknown> = {
    id: entry.id,
    tier: entry.tier,
    inputSha256: entry.pptx.sha256,
    comparison,
    imported: false,
    completed: false,
    passed: false,
  };
  try {
    const pptxPath = resolve(source, entry.pptx.file);
    const bytes = await readAsset(entry.pptx, source, !!values.fetch);
    let pages = Array.from({ length: entry.slides }, (_, i) => i + 1);
    let referenceFile: string | undefined;
    if (comparison === "pdf") {
      const publisher = entry.publisher!;
      const reference = await readAsset(publisher.pdf, source, !!values.fetch);
      referenceFile = resolve(source, publisher.pdf.file);
      stage = "page-mapping";
      pages = publicPairPages(bytes, { slides: entry.slides, ...publisher });
      const loading = getDocument({ data: new Uint8Array(reference) });
      const pdf = await loading.promise;
      try {
        const info = (await pdf.getMetadata()).info as Record<string, unknown>;
        result.pdfInfo = info;
        if (pdf.numPages !== publisher.pages || info.Producer !== publisher.producer)
          throw new Error("The PDF page count or producer differs from its catalog entry.");
      } finally {
        await loading.destroy();
      }
      result.pageMap = pages.map((slide, i) => ({ slide, pdfPage: i + 1 }));
    }
    stage = "import";
    const imported = importPptx(bytes);
    result.imported = true;
    result.diagnostics = imported.diagnostics;
    stage = "content";
    result.content = verifyPublishedImport(entry.id, entry.slides, bytes, imported);
    if (entry.contract) {
      stage = "edit-round-trip";
      verifyRoundTrip({ id: entry.id, ...entry.contract }, bytes);
    }
    if (comparison === "import") {
      result.completed = true;
      result.passed = true;
      result.slides = imported.deck.slides.length;
    } else {
      stage = "table-layout";
      const preparedPath = resolve(directory, "imported.ptica");
      const preparation = spawnSync(process.execPath, [resolve(root, "tests/import-pptx/prepare-layout.ts"), pptxPath, preparedPath], {
        cwd: root,
        encoding: "utf8",
        timeout: 600000,
        maxBuffer: 32 * 1024 * 1024,
      });
      await writeFile(resolve(directory, "prepare-layout.log"), `${preparation.stdout ?? ""}\n${preparation.stderr ?? ""}`);
      if (preparation.error) throw preparation.error;
      if (preparation.status !== 0) throw new Error(`Preparing imported table geometry failed: ${preparation.status}`);
      result.tableLayout = JSON.parse(await readFile(`${preparedPath}.json`, "utf8"));
      const preparedBytes = await readFile(preparedPath);
      const provenance = result.tableLayout as { inputSha256: string; outputSha256: string };
      if (provenance.inputSha256 !== entry.pptx.sha256 || provenance.outputSha256 !== hash(preparedBytes))
        throw new Error("Prepared document does not match the verified import.");
      const prepared = loadDocument(new Uint8Array(preparedBytes));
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
        `import { readFileSync } from "node:fs";\nimport { loadDocument } from ${JSON.stringify(pathToFileURL(resolve(root, "packages/document/src/index.ts")).href)};\nimport { selectPublicPairPages } from ${JSON.stringify(pathToFileURL(resolve(root, "tests/import-pptx/public-pairs.ts")).href)};\nconst imported = loadDocument(new Uint8Array(readFileSync(${JSON.stringify(preparedPath)})));\nexport const deck = selectPublicPairPages(imported.deck, ${JSON.stringify(pages)});\nexport const images = imported.images;\nexport const originalPptx = ${JSON.stringify({ path: pptxPath, sha256: entry.pptx.sha256 })};\n`,
      );
      stage = "compare";
      const processResult = spawnSync(
        process.execPath,
        referenceFile
          ? [resolve(root, "tests/visual/run.ts"), "compare", modulePath, referenceFile, directory, "--reference", "pdf"]
          : [resolve(root, "tests/visual/run.ts"), "powerpoint", modulePath, directory],
        { cwd: root, encoding: "utf8", timeout: 600000, maxBuffer: 32 * 1024 * 1024 },
      );
      await writeFile(resolve(directory, "compare.log"), `${processResult.stdout ?? ""}\n${processResult.stderr ?? ""}`);
      result.exitCode = processResult.status;
      if (processResult.error) throw processResult.error;
      const report = JSON.parse(await readFile(resolve(directory, "report.json"), "utf8"));
      if (!Array.isArray(report.slides))
        throw new Error(`Visual comparison did not complete: ${(report.issues ?? ["see compare.log"]).join(", ")}`);
      if (report.metadata?.pptxOrigin !== "import-source" || report.metadata.pptxSha256 !== entry.pptx.sha256)
        throw new Error("The comparison does not identify the original PPTX.");
      if (
        comparison === "pdf"
          ? report.kind !== "pdf-print-layout" || report.metadata.referenceSha256 !== entry.publisher!.pdf.sha256
          : report.kind !== "desktop-slide-rendering" || !report.metadata.powerpoint
      )
        throw new Error("The comparison does not identify the requested reference.");
      result.completed = report.slides.length === pages.length;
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
    }
  } catch (error) {
    result.error = String(error);
    result.failedStage = stage;
  }
  await writeFile(resolve(directory, "result.json"), `${JSON.stringify(result, null, 2)}\n`);
  results.push(result);
  await writeFile(
    resolve(output, "summary.json"),
    `${JSON.stringify({ revision, sourcePatchSha256: hash(diff), manifestSha256: hash(manifestBytes), measuredAt: new Date().toISOString(), comparison, results }, null, 2)}\n`,
  );
  console.log(`${entry.id}: ${result.error ?? result.verdict ?? (result.passed ? "passed" : "failed")}`);
}
process.exitCode = results.every((r) => r.passed) ? 0 : 1;

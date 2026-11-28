import { execFileSync } from "node:child_process";
import { mkdir, writeFile } from "node:fs/promises";
import { relative, resolve } from "node:path";
import { ROOT } from "./fixtures.ts";
import { LOCAL, loadLocal, localFixtures } from "./local.ts";

const id = process.argv[2] ?? "fidelity";
const fixture = (await localFixtures()).find((f) => f.id === id);
if (!fixture?.reference) throw new Error("指定資料のPowerPoint参照PDFがありません");
await loadLocal(fixture.file, fixture.sha256);
await loadLocal(fixture.reference.file, fixture.reference.sha256);
const output = resolve(ROOT, `out/import-pptx/visual-${id}`);
await mkdir(output, { recursive: true });
const module = resolve(output, "deck.ts");
const sdk = relative(output, resolve(ROOT, "packages/extension-office/src/pptx.ts")).replaceAll("\\", "/");
const pptx = relative(output, resolve(LOCAL, fixture.file)).replaceAll("\\", "/");
await writeFile(
  module,
  `import { readFileSync } from "node:fs";\nimport { importPptx } from ${JSON.stringify(sdk)};\nexport const { deck, images } = importPptx(readFileSync(new URL(${JSON.stringify(pptx)}, import.meta.url)));\n`,
);
try {
  execFileSync(
    process.execPath,
    [resolve(ROOT, "tools/visual/run.ts"), "compare", module, resolve(LOCAL, fixture.reference.file), output, "--reference", "desktop"],
    { stdio: "inherit" },
  );
} catch (error) {
  process.exitCode = 1;
  console.error("描画比較は未達です。既存の出力用の厳密な閾値を維持しています。", String(error));
}

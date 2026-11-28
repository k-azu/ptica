// node tools/import-pptx/prepare-layout.ts input.pptx output.cupptx
// 本番SDKと同じ表の寸法確定経路を使い、比較可能な文書を保存する。
import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { build } from "esbuild";
import { saveDocument } from "../../packages/extension-office/src/document.ts";
import { Editor, type Operation } from "../../packages/extension-office/src/model.ts";
import { importPptx } from "../../packages/extension-office/src/pptx.ts";
import { openPage } from "../visual/browser.ts";
import { fileFontMetrics, hash } from "../visual/environment.ts";

const [input, output] = process.argv.slice(2);
assert.ok(input && output, "入力PPTXと出力cupptxのパスを指定してください");
assert.notEqual(resolve(input), resolve(output), "原本と異なる出力先を指定してください");
const source = readFileSync(input);
const imported = importPptx(source);
const editor = new Editor(imported.deck);
const bundle = await build({
  stdin: {
    resolveDir: process.cwd(),
    contents: `import { prepareImportedTables } from './packages/extension-office/src/renderer.ts';
      window.prepareTables = (deck, metrics) => prepareImportedTables(deck, { document, fontMetrics: family => metrics[family] });`,
  },
  bundle: true,
  format: "iife",
  write: false,
});
const { page, close } = await openPage();
try {
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const operations = await page.evaluate(
    ({ deck, metrics }) =>
      (window as unknown as { prepareTables(deck: unknown, metrics: unknown): Promise<Operation[]> }).prepareTables(deck, metrics),
    { deck: editor.deck, metrics: fileFontMetrics(editor.deck, resolve("tools/visual/fonts.conf")) },
  );
  if (operations.length) assert.ok(editor.transact({ operations }).ok, "表の行高を確定できませんでした");
  const bytes = saveDocument(editor.deck, imported.images);
  mkdirSync(dirname(output), { recursive: true });
  writeFileSync(output, bytes);
  writeFileSync(
    `${output}.json`,
    JSON.stringify({ input, inputSha256: hash(source), outputSha256: hash(bytes), operations, diagnostics: imported.diagnostics }, null, 2),
  );
  console.log(`表の寸法確定: ${operations.length}操作、保存先: ${output}`);
} finally {
  await close();
}

import { strict as assert } from "node:assert";
import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { parseArgs } from "node:util";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import { createParagraph, createTextRun, Editor, type SlideElement } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { openPptxPackage } from "../../packages/ooxml/src/import/index.ts";
import { load, manifest, ROOT } from "./fixtures.ts";
import { LOCAL, loadLocal, localFixtures, prepareLocal } from "./local.ts";
import { probe } from "./probe.ts";

const { values } = parseArgs({ options: { "local-source": { type: "string" } } });
const inputs: { id: string; bytes: Uint8Array; hiddenLayoutPageNumbers?: Record<number, string> | undefined }[] = await Promise.all(
  (await manifest("all")).map(async (f) => ({ id: f.id, bytes: await load(f), hiddenLayoutPageNumbers: f.hiddenLayoutPageNumbers })),
);
if (values["local-source"]) {
  await prepareLocal(values["local-source"]);
  for (const fixture of await localFixtures()) inputs.push({ id: fixture.id, bytes: await loadLocal(fixture.file, fixture.sha256) });
}
const reports = [];
const flatten = (els: SlideElement[]): SlideElement[] => els.flatMap((e) => (e.type === "group" ? flatten(e.children) : [e]));
const texts = (els: SlideElement[]) =>
  flatten(els)
    .flatMap((e) => (e.type === "table" ? e.cells.map((c) => c.text) : e.type === "shape" && e.text ? [e.text] : []))
    .flatMap((text) => text.paragraphs.flatMap((p) => p.inlines.filter((i) => i.type === "text").map((i) => i.text)));
const out = resolve(ROOT, "out/import-pptx/converted");
await mkdir(out, { recursive: true });
for (const input of inputs) {
  const original = probe(input.bytes).inventory!,
    start = performance.now(),
    result = importPptx(input.bytes),
    ms = performance.now() - start;
  const affected = result.diagnostics.some((d) => d.action === "missing");
  assert.equal(result.deck.slides.length, original.slides);
  if (!affected)
    for (const [i, part] of openPptxPackage(input.bytes).slides.entries()) {
      let explicit = flatten(result.deck.slides[i]!.elements);
      const expectedNumber = input.hiddenLayoutPageNumbers?.[i + 1];
      if (expectedNumber !== undefined) {
        // These source slides contain body text and inherit a hidden number from their layout.
        const numbers = explicit.filter((e) => e.type === "shape" && e.pageNumber);
        assert.equal(numbers.length, 1);
        const number = numbers[0]!;
        assert.ok(number.type === "shape" && number.placeholder?.kind === "slideNumber" && number.placeholder.sourceId);
        assert.equal(number.pageNumber!.visible, false);
        assert.equal(texts([number]).join(""), expectedNumber);
        explicit = explicit.filter((e) => e !== number);
      }
      assert.equal(texts(explicit).join(""), original.slideTexts.find((s) => s.part === part.part)!.texts.join(""), `${input.id}: 本文`);
    }
  const saved = saveDocument(result.deck, result.images),
    loaded = loadDocument(saved);
  assert.deepEqual(loaded.deck, result.deck);
  assert.deepEqual(Object.values(loaded.images), Object.values(result.images));
  const editor = new Editor(result.deck),
    first = flatten(editor.deck.slides[0]?.elements ?? []).find((e) => e.type === "table" || (e.type === "shape" && e.text));
  const beforeEdit = editor.deck;
  if (first) {
    assert.equal(
      editor.transact({
        operations: [
          {
            type: "replaceText",
            elementId: first.id,
            ...(first.type === "table" ? { cellId: first.cells[0]!.id } : {}),
            from: 0,
            to: 0,
            paragraphs: [createParagraph([createTextRun("編集確認")])],
          },
        ],
      }).ok,
      true,
    );
    assert.equal(editor.undo()?.ok, true);
    assert.deepEqual(editor.deck, beforeEdit);
    assert.equal(editor.redo()?.ok, true);
  }
  const exported = exportPptx(result.deck, { resolveAsset: (a) => result.images[a.id]! });
  await writeFile(resolve(out, `${input.id}.ptica`), saved);
  await writeFile(resolve(out, `${input.id}.pptx`), exported.data);
  await writeFile(resolve(out, `${input.id}.json`), JSON.stringify(result.deck));
  reports.push({
    id: input.id,
    ms,
    slides: result.deck.slides.length,
    assets: result.deck.assets.length,
    diagnostics: result.diagnostics,
    contentStatus: affected ? "代替表示あり・完全変換の合格対象外" : "本文一致・編集・保存確認済み",
  });
  console.log(
    `${input.id}: ${result.deck.slides.length}枚、${result.deck.assets.length}画像、${ms.toFixed(1)}ms、診断${result.diagnostics.length}件`,
  );
}
await writeFile(
  resolve(out, "report.json"),
  `${JSON.stringify({ stage: "P2", scope: "単回の動作確認。速度の合否は別の30回測定で判定", localFiles: values["local-source"] ? LOCAL : undefined, reports }, null, 2)}\n`,
);

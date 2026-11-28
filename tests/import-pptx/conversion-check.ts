import { strict as assert } from "node:assert";
import { parseArgs } from "node:util";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import { createParagraph, createTextRun, Editor, type SlideElement } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { openPptxPackage } from "../../packages/ooxml/src/import/index.ts";
import { load, manifest, prepare, verifyInventory } from "./fixtures.ts";
import { packageInventory, sourceInventory } from "./probe.ts";

const { values } = parseArgs({ options: { fetch: { type: "boolean" } } });
const fixtures = await manifest();
await prepare(fixtures, values.fetch ?? false);
const flatten = (els: SlideElement[]): SlideElement[] => els.flatMap((e) => (e.type === "group" ? flatten(e.children) : [e]));
const texts = (els: SlideElement[]) =>
  flatten(els)
    .flatMap((e) => (e.type === "table" ? e.cells.map((c) => c.text) : e.type === "shape" && e.text ? [e.text] : []))
    .flatMap((text) => text.paragraphs.flatMap((p) => p.inlines.filter((i) => i.type === "text").map((i) => i.text)));
for (const input of fixtures) {
  const bytes = await load(input);
  const original = sourceInventory(bytes);
  verifyInventory(input, original);
  verifyInventory({ ...input, expected: { ...input.expected, ...input.packageExpected } }, packageInventory(bytes));
  const result = importPptx(bytes);
  const affected = result.diagnostics.some((d) => d.action === "missing");
  assert.equal(result.deck.slides.length, original.slides);
  if (!affected)
    for (const [i, part] of openPptxPackage(bytes).slides.entries()) {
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
  const exported = exportPptx(editor.deck, { resolveAsset: (asset) => result.images[asset.id]! });
  const reopened = importPptx(exported.data);
  assert.equal(reopened.deck.slides.length, original.slides, input.id);
  if (first) assert.ok(texts(reopened.deck.slides[0]!.elements).join("").includes("編集確認"), input.id);
  console.log(input.id);
}
console.log(`Verified ${fixtures.length} pinned PPTX inputs.`);

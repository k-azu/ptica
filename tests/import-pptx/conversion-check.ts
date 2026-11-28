import { strict as assert } from "node:assert";
import { unzipSync } from "fflate";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import { createParagraph, createTextRun, Editor, type SlideElement } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { openPptxPackage } from "../../packages/ooxml/src/import/index.ts";
import { type Fixture, generateFixture, hash, manifest, verifyBytes, verifyInventory } from "./fixtures.ts";
import { extract, packageInventory, sourceInventory } from "./probe.ts";
import { NS, parseSaxes, textOf, walk, type XmlNode } from "./xml.ts";

const flatten = (els: SlideElement[]): SlideElement[] => els.flatMap((e) => (e.type === "group" ? flatten(e.children) : [e]));
const textBodies = (els: SlideElement[]) =>
  flatten(els).flatMap((e) => (e.type === "table" ? e.cells.map((c) => c.text) : e.type === "shape" && e.text ? [e.text] : []));
const texts = (els: SlideElement[]) =>
  textBodies(els).flatMap((text) => text.paragraphs.flatMap((p) => p.inlines.filter((i) => i.type === "text").map((i) => i.text)));
type Contract = Omit<Fixture, "source" | "sha256" | "functional">;
export function verifyImport(input: Contract, bytes: Uint8Array) {
  const original = sourceInventory(bytes);
  verifyInventory(input, original);
  const pkg = openPptxPackage(bytes);
  verifyInventory({ ...input, expected: { ...input.expected, ...input.packageExpected } }, packageInventory(pkg));
  const result = importPptx(bytes);
  assert.equal(result.deck.slides.length, original.slides, input.id);
  assert.deepEqual(
    {
      parts: result.deck.assets.length,
      bytes: Object.values(result.images).reduce((sum, image) => sum + image.length, 0),
      logicalPixels: result.deck.assets.reduce((sum, asset) => sum + asset.pixelWidth * asset.pixelHeight, 0),
    },
    input.media,
    input.id,
  );
  const diagnostics = result.diagnostics.map(({ code, action }) => ({ code, action })).sort((a, b) => a.code.localeCompare(b.code));
  assert.deepEqual(diagnostics, input.expectedDiagnostics ?? [], input.id);
  for (const [i, part] of pkg.slides.entries()) {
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
  return result;
}

export function verifyRoundTrip(input: Contract, bytes: Uint8Array) {
  const result = verifyImport(input, bytes);
  const media = unzipSync(bytes, { filter: (part) => part.name.startsWith("ppt/media/") });
  const sourceMedia = new Set(Object.values(media).map((part) => hash(part)));
  for (const [id, image] of Object.entries(result.images))
    assert.ok(sourceMedia.has(hash(image)), `${input.id}: imported image ${id} differs from the source media`);
  const saved = saveDocument(result.deck, result.images),
    loaded = loadDocument(saved);
  assert.deepEqual(loaded.deck, result.deck);
  assert.deepEqual({ ...loaded.images }, { ...result.images });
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
  // Read the emitted native XML independently of Ptica's importer.
  const emitted = new Map(sourceInventory(exported.data).slideTexts.map((slide) => [slide.part, slide.texts.join("")]));
  for (const [i, slide] of openPptxPackage(exported.data).slides.entries()) {
    assert.equal(emitted.get(slide.part), texts(editor.deck.slides[i]!.elements).join(""), `${input.id}: exported slide ${i + 1}`);
  }
  const reopened = importPptx(exported.data);
  assert.equal(reopened.deck.slides.length, result.deck.slides.length, input.id);
  if (first) assert.ok(texts(reopened.deck.slides[0]!.elements).join("").includes("編集確認"), input.id);
}

function children(node: XmlNode, namespace: string, name: string) {
  return node.children.filter(
    (child): child is XmlNode => typeof child !== "string" && child.namespace === namespace && child.name === name,
  );
}

function sourceParagraphs(xml: Uint8Array) {
  const paragraphs: string[] = [];
  for (const node of walk(parseSaxes(new TextDecoder().decode(xml)))) {
    if (!(node.name === "sp" && node.namespace === NS.presentation) && !(node.name === "tc" && node.namespace === NS.drawing)) continue;
    for (const body of children(node, node.namespace, "txBody")) {
      for (const paragraph of children(body, NS.drawing, "p")) {
        // Page numbers and other dynamic fields are resolved during import.
        if (children(paragraph, NS.drawing, "fld").length) continue;
        const text = children(paragraph, NS.drawing, "r")
          .flatMap((run) => children(run, NS.drawing, "t").map(textOf))
          .join("")
          .replace(/[\r\n\v]/g, "");
        if (text.trim()) paragraphs.push(text);
      }
    }
  }
  return paragraphs;
}

export function verifyPublishedImport(id: string, slides: number, bytes: Uint8Array, result: ReturnType<typeof importPptx>) {
  const parts = extract(bytes);
  const original = openPptxPackage(bytes);
  assert.equal(original.slides.length, slides, id);
  assert.equal(result.deck.slides.length, slides, id);
  let paragraphs = 0;
  for (const [index, part] of original.slides.entries()) {
    const remaining = new Map<string, number>();
    for (const body of textBodies(result.deck.slides[index]!.elements)) {
      for (const paragraph of body.paragraphs) {
        const value = paragraph.inlines
          .filter((i) => i.type === "text")
          .map((i) => i.text)
          .join("");
        remaining.set(value, (remaining.get(value) ?? 0) + 1);
      }
    }
    for (const expected of sourceParagraphs(parts[part.part]!)) {
      const count = remaining.get(expected) ?? 0;
      assert.ok(count > 0, `${id}: missing source paragraph on slide ${index + 1} (${part.part})`);
      remaining.set(expected, count - 1);
      paragraphs++;
    }
  }
  const reopened = loadDocument(saveDocument(result.deck, result.images));
  assert.deepEqual(reopened.deck, result.deck, id);
  assert.deepEqual({ ...reopened.images }, { ...result.images }, id);
  return { slides, paragraphs };
}

if (import.meta.main) {
  for (const fixture of (await manifest()).filter((input) => !input.functional)) {
    const bytes = generateFixture(fixture.source);
    verifyBytes(fixture, bytes);
    verifyRoundTrip(fixture, bytes);
    console.log(fixture.id);
  }
}

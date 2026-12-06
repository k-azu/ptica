import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { resolvedTextBody } from "../../packages/core/src/index.ts";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import { createParagraph, createTextRun, Editor, type SlideElement, validateDeck } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { groupTextCase } from "./group-text-case.ts";

const bytes = groupTextCase(),
  result = importPptx(bytes);
const leaves = (els: SlideElement[]): SlideElement[] => els.flatMap((e) => (e.type === "group" ? leaves(e.children) : [e]));

it.each([
  [0, 1, 1],
  [1, 0.5, 0.5],
  [2, 2, 2],
  [3, 2, 1],
  [4, 1, 1],
  [5, 1, 1],
])("条件%d: 座標のみを倍率%s/%sで解決し、文字と線の保存値へ重ねて掛けない", (index, sx, sy) => {
  expect(result.diagnostics).toEqual([]);
  expect(validateDeck(result.deck)).toEqual([]);
  const [shape, connector] = leaves(result.deck.slides[index!]!.elements);
  expect(shape!.frame).toMatchObject({ x: 1000000 + 200000 * sx!, y: 1000000 + 100000 * sy!, cx: 3600000 * sx!, cy: 1500000 * sy! });
  expect(connector!.frame).toMatchObject({ cx: 3600000 * sx!, cy: 0 });
  const expectedLine = { kind: "solid", width: 25400, dash: "dash", headEnd: { type: "triangle", width: "lg", length: "sm" } };
  expect(shape).toMatchObject({ line: expectedLine });
  expect(connector).toMatchObject({ line: expectedLine });
  if (shape?.type !== "shape" || !shape.text) throw new Error("文字図形がありません");
  const scale = index === 5 ? 0.75 : 1;
  expect(shape.text.paragraphs[0]!.inlines[0]!.style.size).toBe(2400);
  const text = resolvedTextBody(shape.text);
  expect(shape.text.insets).toEqual({ left: 91440, right: 91440, top: 45720, bottom: 45720 });
  expect(text.paragraphs[0]).toMatchObject({
    marginLeft: 91440,
    indent: -45720,
    lineSpacing: { kind: "percent", value: 120000 },
    spaceBefore: { kind: "points", value: 200 },
    spaceAfter: { kind: "points", value: 300 },
    bullet: { kind: "char", char: "•", size: 80000 },
    endStyle: { size: 2000 * scale, characterSpacing: 120 },
    inlines: [
      { type: "text", style: { size: 2400 * scale, characterSpacing: 120 } },
      { type: "break", style: { size: 2400 * scale } },
      // 自動縮小の18pt×75%は、PowerPointの描画時には14ptへ丸められる。
      { type: "text", style: { size: index === 5 ? 1400 : 1800 } },
    ],
  });
  expect(text.paragraphs[1]).toMatchObject({
    lineSpacing: { kind: "points", value: 2200 },
    inlines: [{ style: { size: 1600 * scale } }],
  });
});

it("入れ子内の本文を編集・Undo/Redo・保存し、文字と線を再出力できる", () => {
  const editor = new Editor(result.deck),
    original = editor.deck;
  const id = leaves(original.slides[4]!.elements)[0]!.id;
  expect(
    editor.transact({
      operations: [{ type: "replaceText", elementId: id, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("編集")])] }],
    }).ok,
  ).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(original);
  expect(editor.redo()?.ok).toBe(true);
  const loaded = loadDocument(saveDocument(editor.deck, {}));
  expect(loaded.deck).toEqual(editor.deck);
  // Windowsで作った資料（メイリオ）なので、macOSでの置き換わりは診断しない。
  const exported = exportPptx(loaded.deck, { fonts: { targets: ["windows"] } });
  expect(exported.diagnostics).toEqual([]);
  expect(importPptx(exported.data).diagnostics).toEqual([]);
  expect(groupTextCase()).toEqual(bytes);
});

it("保存済み文字縮小率の百分率表記を整数表記と同じ値へ解決する", () => {
  const files = unzipSync(bytes),
    path = "ppt/slides/slide6.xml";
  files[path] = strToU8(strFromU8(files[path]!).replace('fontScale="75000"', 'fontScale="75.000%"'));
  expect(importPptx(zipSync(files))).toEqual(result);
});

it.each(["20000", "20%"])("行間削減%sは割合行間から差し引き、固定行間と段落余白は保持する", (reduction) => {
  const files = unzipSync(bytes),
    path = "ppt/slides/slide6.xml";
  files[path] = strToU8(strFromU8(files[path]!).replace('fontScale="75000"', `fontScale="75%" lnSpcReduction="${reduction}"`));
  const imported = importPptx(zipSync(files));
  const expected = structuredClone(result.deck);
  const shape = leaves(expected.slides[5]!.elements)[0]!;
  if (shape.type !== "shape" || !shape.text) throw new Error("本文がありません");
  shape.text.autofit = { kind: "shrinkText", fontScale: 75000, lineSpacingReduction: 20000 };
  expect(imported.deck).toEqual(expected);
  const visible = resolvedTextBody(shape.text);
  expect(visible.paragraphs[0]!.lineSpacing).toEqual({ kind: "percent", value: 100000 });
  expect(visible.paragraphs[1]!.lineSpacing).toEqual({ kind: "points", value: 2200 });
  expect(imported.diagnostics).toEqual(result.diagnostics);
});

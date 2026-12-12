import { type ChartElement, chartExtension, chartFromTsv, createChart } from "@ptica/extension-chart";
import { Editor, ExtensionRegistry } from "@ptica/extension-office/app-api";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createSlide, moveBy, validateDeck } from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "@ptica/extension-office/pptx";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";

function fixture(style?: { legacy: number; modern?: number }) {
  const deck = createEmptyDeck(),
    chart = chartFromTsv("項目\t売上\nA\t10\nB\t20", "bar");
  if (style) chart.style = style;
  deck.slides.push(createSlide("s", [createChart("c", createFrame(0, 0, 4000000, 3000000), chart)]));
  return deck;
}
const chart = (deck: ReturnType<typeof fixture>) => (deck.slides[0]!.elements[0] as ChartElement).data;
const modernNs = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
const mcNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const part = "ppt/charts/chart1.xml";
function raw(branch: string) {
  const files = unzipSync(exportPptx(fixture()).data);
  files[part] = strToU8(strFromU8(files[part]!).replace("<c:chart>", `${branch}<c:chart>`));
  return zipSync(files);
}
const alternate = (choice: string, requires = "x", extra = "") =>
  `<mc:AlternateContent xmlns:mc="${mcNs}" xmlns:x="${modernNs}" xmlns:unknown="urn:future"><mc:Choice Requires="${requires}"${extra}>${choice}</mc:Choice><mc:Fallback><c:style val="18"/></mc:Fallback></mc:AlternateContent>`;

it("原本の拡張番号と旧形式向けの番号を読み、ネイティブな互換分岐に保持する", () => {
  for (const [modern, legacy] of [
    [118, 18],
    [102, 2],
    [101, 1],
    [148, 48],
  ]) {
    const imported = importPptx(
      raw(
        `<mc:AlternateContent xmlns:mc="${mcNs}" xmlns:modern="${modernNs}"><mc:Choice Requires="modern"><modern:style val="${modern}"/></mc:Choice><mc:Fallback><c:style val="${legacy}"/></mc:Fallback></mc:AlternateContent>`,
      ),
    );
    expect(chart(imported.deck).style).toEqual({ legacy, modern });
    expect(imported.diagnostics.map((d) => d.code)).toEqual(["approximated-chart-style"]);
    expect(validateDeck(imported.deck)).toEqual([]);
    expect(loadDocument(saveDocument(imported.deck, {})).deck).toEqual(imported.deck);
    const output = exportPptx(imported.deck),
      xml = strFromU8(unzipSync(output.data)[part]!);
    expect(xml).toContain(`<c14:style val="${modern}"/>`);
    expect(xml).toContain(`<c:style val="${legacy}"/>`);
    expect(exportPptx(imported.deck).data).toEqual(output.data);
    expect(chart(importPptx(output.data).deck)).toEqual(chart(imported.deck));
  }
});

it("スタイル未指定と明示した2を区別し、旧形式だけでも保持する", () => {
  for (const style of [undefined, { legacy: 2 }, { legacy: 48 }]) {
    const deck = fixture(style),
      output = exportPptx(deck);
    expect(chart(importPptx(output.data).deck).style).toEqual(style);
    expect(strFromU8(unzipSync(output.data)[part]!).includes("<c:style")).toBe(!!style);
  }
});

it("未知の機能・属性・条件を含むc14分岐は対応済みと扱わず、従来の代替を診断する", () => {
  for (const branch of [
    alternate('<x:future val="118"/>'),
    alternate('<x:style val="118"/><x:future/>'),
    alternate('<x:style val="118"/>', "x unknown"),
    alternate('<x:style val="118" future="1"/>'),
    alternate('<x:style val="149"/>'),
    alternate('<x:style val="118"/>', "x", ' unknown:flag="1"'),
  ]) {
    const imported = importPptx(raw(branch));
    expect(chart(imported.deck).style).toEqual({ legacy: 18 });
    expect(imported.diagnostics.map((d) => d.code)).toContain("alternate-content-fallback");
  }
});

it("スタイル編集・値の変更・移動を混ぜ、Undo/Redo後もネイティブ番号とデータを保持する", () => {
  const editor = new Editor(fixture({ legacy: 18, modern: 118 }), { extensions: chartExtension.model }),
    before = editor.deck;
  let seed = 19;
  for (let i = 0; i < 25; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const next = structuredClone(chart(editor.deck));
    next.style = { legacy: (seed % 48) + 1, modern: (seed % 48) + 101 };
    next.series[0]!.values[0] = i + 10;
    expect(editor.transact({ operations: [{ type: "setCustomData", elementId: "c", dataVersion: 1, data: next }] }).ok).toBe(true);
    expect(editor.transact({ operations: moveBy(editor.deck, ["c"], 100, 200) }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
  expect(chart(importPptx(exportPptx(after).data).deck)).toEqual(chart(after));
  for (const style of [{ legacy: 0 }, { legacy: 49 }, { legacy: 2, modern: 100 }, { legacy: 2, modern: 149 }, { legacy: 1.5 }])
    expect(chartExtension.model.diagnostics(fixture(style)).length).toBeGreaterThan(0);
});

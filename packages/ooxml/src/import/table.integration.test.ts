import { resolvedTextBody } from "@ptica/core/engine";
import { createEmptyDeck, createSlide, Editor, setPlainText, type TableElement, validateDeck } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { tableDeck } from "../../examples/table-deck.ts";
import { NS } from "./xml.ts";

const cell = (text: string, attributes = "", props = "", bodyProps = "") =>
  `<a:tc ${attributes}><a:txBody><a:bodyPr>${bodyProps}</a:bodyPr><a:lstStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle><a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr ${props}/></a:tc>`;
const frame = (rows: string, props = "") =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="表"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="100" y="200"/><a:ext cx="6000000" cy="2000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr>${props}</a:tblPr><a:tblGrid><a:gridCol w="1000000"/><a:gridCol w="2000000"/><a:gridCol w="3000000"/></a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
const ordinary = () =>
  frame(
    `<a:tr h="500000">${cell("甲", "", 'marL="100" anchor="b"', '<a:normAutofit fontScale="75%"/>')}${cell("乙")}${cell("丙")}</a:tr><a:tr h="1500000">${cell("丁")}${cell("戊")}${cell("己")}</a:tr>`,
  );
const merged = () =>
  frame(
    `<a:tr h="500000">${cell("結合", 'rowSpan="2" gridSpan="2"')}${cell("", 'hMerge="1" rowSpan="2"')}${cell("右上")}</a:tr><a:tr h="1500000">${cell("", 'vMerge="1" gridSpan="2"')}${cell("", 'hMerge="1" vMerge="1"')}${cell("右下")}</a:tr>`,
  );
async function fixture(xml = ordinary()) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const parts = (await exportPptxParts(deck)).data;
  parts.set(
    "ppt/slides/slide1.xml",
    `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree>${xml}</p:spTree></p:cSld></p:sld>`,
  );
  return zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}
function first(bytes: Uint8Array) {
  const result = importPptx(bytes);
  const table = result.deck.slides[0]!.elements[0]!;
  expect(table.type).toBe("table");
  return { ...result, table: table as TableElement };
}

describe("ネイティブ表の取り込み", () => {
  it("独立したXMLの行列寸法・本文・書式とtcPr余白を保持する", async () => {
    const { table, diagnostics, deck } = first(await fixture());
    expect(diagnostics).toEqual([]);
    expect(validateDeck(deck)).toEqual([]);
    expect(table).toMatchObject({
      name: "表",
      frame: { x: 100, y: 200, cx: 6000000, cy: 2000000 },
      columns: [1000000, 2000000, 3000000].map((width) => ({ width })),
      rows: [500000, 1500000].map((height) => ({ height })),
    });
    expect(table.cells).toHaveLength(6);
    expect(table.cells[0]).toMatchObject({
      row: 0,
      column: 0,
      rowSpan: 1,
      columnSpan: 1,
      fill: { kind: "none" },
      borders: { left: { kind: "none" } },
      text: {
        insets: { left: 100, top: 45720, right: 91440, bottom: 45720 },
        anchor: "bottom",
        autofit: { kind: "shrinkText", fontScale: 75000 },
        paragraphs: [
          { align: "center", inlines: [{ text: "甲", style: { size: 2000, bold: true, color: { kind: "rgb", value: "123456" } } }] },
        ],
      },
    });
    expect(resolvedTextBody(table.cells[0]!.text).paragraphs[0]!.inlines[0]!.style.size).toBe(1500);
    expect(table.cells[1]!.text.paragraphs[0]!.inlines[0]!.style.size).toBe(2000);
  });
  it("直接の単色・罫線を読み、未対応の表スタイル・対角線は位置付き診断にする", async () => {
    const xml = ordinary()
      .replace("<a:tblPr>", "<a:tblPr><a:tableStyleId>{style}</a:tableStyleId>")
      .replace(
        '<a:tcPr marL="100" anchor="b"/>',
        '<a:tcPr><a:lnL w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:lnL><a:lnR><a:noFill/></a:lnR><a:lnTlToBr/><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:tcPr>',
      );
    const { table, diagnostics } = first(await fixture(xml));
    expect(table.cells[0]).toMatchObject({
      fill: { kind: "solid", color: { kind: "rgb", value: "ABCDEF" } },
      borders: { left: { kind: "solid", width: 12700, dash: "dash", color: { kind: "rgb", value: "FF0000" } }, right: { kind: "none" } },
    });
    expect(diagnostics).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          code: "unsupported-table-style",
          action: "approximated",
          source: { part: "ppt/slides/slide1.xml", slideNumber: 1, elementId: table.id },
        }),
        expect.objectContaining({ code: "unsupported-table-border" }),
      ]),
    );
  });
  it("横・縦を合わせた結合を先頭セル一つで表現する", async () => {
    const { table, diagnostics } = first(await fixture(merged()));
    expect(diagnostics).toEqual([]);
    expect(table.cells.map(({ row, column, rowSpan, columnSpan }) => ({ row, column, rowSpan, columnSpan }))).toEqual([
      { row: 0, column: 0, rowSpan: 2, columnSpan: 2 },
      { row: 0, column: 2, rowSpan: 1, columnSpan: 1 },
      { row: 1, column: 2, rowSpan: 1, columnSpan: 1 },
    ]);
  });
  it("結合の継続位置に異なる書式があれば診断し、黙って捨てない", async () => {
    const xml = merged().replace(cell("", 'hMerge="1" rowSpan="2"'), cell("", 'hMerge="1" rowSpan="2"', 'marL="100"'));
    const result = first(await fixture(xml));
    expect(result.table.cells).toHaveLength(3);
    expect(result.diagnostics).toMatchObject([{ code: "unsupported-merged-cell-style", action: "approximated" }]);
  });
  it("reports a differing continuation border in a horizontal merge and retains the anchor border", async () => {
    // digital-workshop, slide 24: the two physical cells specify different left borders.
    const row = (continuationColor: string) => {
      const bordered = (text: string, attrs: string, color: string) =>
        cell(text, attrs).replace(
          "<a:tcPr />",
          `<a:tcPr><a:lnL w="12700"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:lnL></a:tcPr>`,
        );
      return frame(
        `<a:tr h="2000000">${bordered("anchor", 'gridSpan="2"', "123456")}${bordered("", 'hMerge="1"', continuationColor)}${cell("next")}</a:tr>`,
      );
    };
    const control = first(await fixture(row("123456")));
    expect(control.diagnostics).toEqual([]);
    const changed = first(await fixture(row("654321")));
    expect(changed.diagnostics).toMatchObject([
      { code: "unsupported-merged-cell-style", action: "approximated", source: { slideNumber: 1 } },
    ]);
    expect(changed.table.cells).toEqual(control.table.cells);
    expect(changed.table.cells.map((c) => [c.column, c.columnSpan])).toEqual([
      [0, 2],
      [2, 1],
    ]);
    expect(changed.table.cells[0]!.borders.left).toMatchObject({ color: { value: "123456" } });
  });
  it.each([
    (x: string) => x.replace('gridSpan="2"', 'gridSpan="4"'),
    (x: string) => x.replace('rowSpan="2"', 'rowSpan="0"'),
    (x: string) => x.replace('hMerge="1" rowSpan="2"', ""),
    (x: string) => x.replace('hMerge="1" rowSpan="2"', 'vMerge="1"'),
    (x: string) => x.replace('hMerge="1" rowSpan="2"', 'hMerge="1" gridSpan="2"'),
    (x: string) => x.replace("<a:t></a:t>", "<a:t>消せない本文</a:t>"),
    (x: string) => x.replace(cell("右上"), ""),
  ])("不正な寸法・結合・セル欠落や継続セルの本文を拒否する #%#", async (change) => {
    const bytes = await fixture(change(merged()));
    expect(() => importPptx(bytes)).toThrow(expect.objectContaining({ code: "invalid-table" }));
  });
  it("表も要素・文字数上限に数え、上限を広げない", async () => {
    const bytes = await fixture();
    expect(() => importPptx(bytes, { limits: { elements: 6 } })).toThrow(/output elements/);
    expect(() => importPptx(bytes, { limits: { elements: 7, textCharacters: 5 } })).toThrow(/output characters/);
    expect(importPptx(bytes, { limits: { elements: 7, textCharacters: 6 } }).diagnostics).toEqual([]);
  });
  it("グループの非一様拡縮後も整数の行列寸法の合計を外枠に一致させる", async () => {
    const xml = `<p:grpSp><p:nvGrpSpPr/><p:grpSpPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="1000001" cy="1000000"/><a:chOff x="100" y="200"/><a:chExt cx="6000000" cy="2000000"/></a:xfrm></p:grpSpPr>${ordinary()}</p:grpSp>`;
    const result = importPptx(await fixture(xml)),
      group = result.deck.slides[0]!.elements[0]!;
    expect(result.diagnostics).toEqual([]);
    expect(group).toMatchObject({
      type: "group",
      children: [
        {
          type: "table",
          frame: { x: 10, y: 20, cx: 1000001, cy: 1000000 },
          columns: [166667, 333334, 500000].map((width) => ({ width })),
          rows: [250000, 750000].map((height) => ({ height })),
        },
      ],
    });
  });
  it("保存外枠と行列合計の不一致を診断して比率を保持する", async () => {
    const { table, diagnostics } = first(await fixture(ordinary().replace('cx="6000000"', 'cx="3000000"')));
    expect(table.columns.map((c) => c.width)).toEqual([500000, 1000000, 1500000]);
    expect(diagnostics).toMatchObject([{ code: "invalid-table-size" }]);
  });
  it("外枠が本文で拡大済みでも保存行高を比例配分せず、計測前の下限として保持する", async () => {
    const { table, diagnostics, deck } = first(await fixture(ordinary().replace('cy="2000000"', 'cy="3000000"')));
    expect(table.rows.map((r) => r.height)).toEqual([500000, 1500000]);
    expect(table.frame.cy).toBe(2000000);
    expect(validateDeck(deck)).toEqual([]);
    expect(diagnostics).toMatchObject([{ code: "table-row-height-pending" }]);
  });
  it.each([false, true])("最小行高0の表を欠損させず本文・行高を再出力できる（全行0: %s）", async (all) => {
    const xml = all ? ordinary().replaceAll(/h="(?:500000|1500000)"/g, 'h="0"') : ordinary().replace('h="500000"', 'h="0"');
    const { table, deck, diagnostics } = first(await fixture(xml));
    expect(table.rows.map((r) => r.height)).toEqual([0, all ? 0 : 1500000]);
    expect(table.cells).toHaveLength(6);
    expect(validateDeck(deck)).toEqual([]);
    expect(diagnostics.some((d) => d.action === "missing")).toBe(false);
    const again = first((await exportPptx(deck)).data).table;
    expect(again.rows.map((r) => r.height)).toEqual(table.rows.map((r) => r.height));
    expect(again.cells.map((c) => c.text)).toEqual(table.cells.map((c) => c.text));
  });
  it("Core対応範囲外の表は代替枠と診断を返す", async () => {
    const result = importPptx(await fixture(ordinary().replace("<p:xfrm>", '<p:xfrm rot="60000">')));
    expect(result.deck.slides[0]!.elements[0]!.type).toBe("shape");
    expect(result.diagnostics).toMatchObject([{ code: "unsupported-table", action: "missing" }]);
  });
  it("既存の結合表を取り込み、セルを編集・Undo/Redo・保存・再出力できる", async () => {
    const source = tableDeck(),
      imported = importPptx((await exportPptx(source)).data);
    expect(imported.diagnostics).toEqual([]);
    for (const [i, slide] of imported.deck.slides.entries()) {
      const actual = slide.elements[0] as TableElement,
        expected = source.slides[i]!.elements[0] as TableElement;
      expect(actual.columns.map((c) => c.width)).toEqual(expected.columns.map((c) => c.width));
      expect(actual.rows.map((r) => r.height)).toEqual(expected.rows.map((r) => r.height));
      const resolved = expected.cells.map(({ id: _id, ...cell }) => cell);
      expect(actual.cells.map(({ id: _id, ...cell }) => cell)).toEqual(resolved);
    }
    const editor = await Editor.create(imported.deck, { yieldControl: async () => {} }),
      before = editor.deck;
    const table = before.slides[0]!.elements[0] as TableElement;
    expect(
      editor.transact({ operations: setPlainText(editor.deck, { elementId: table.id, cellId: table.cells[0]!.id }, "表を編集") }).ok,
    ).toBe(true);
    const edited = editor.deck;
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(edited);
    expect(importPptx((await exportPptx(edited)).data).diagnostics).toEqual([]);
  });
});

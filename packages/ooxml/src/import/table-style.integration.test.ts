import { createEmptyDeck, createSlide, Editor, setTableCellProps, type TableElement } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { TABLE_STYLE_ID, TABLE_STYLE_XML } from "../../../../tests/import-pptx/table-style-case.ts";
import { NS } from "./xml.ts";

async function fixture(
  options: { style?: string; properties?: string; cell?: string; mutate?: (parts: Map<string, string | Uint8Array>) => void } = {},
) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const parts = (await exportPptxParts(deck)).data;
  const cell = options.cell ?? "<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>セル</a:t></a:r></a:p></a:txBody><a:tcPr/>";
  const rows = Array.from({ length: 4 }, () => `<a:tr h="1000000">${`<a:tc>${cell}</a:tc>`.repeat(3)}</a:tr>`).join("");
  parts.set(
    "ppt/slides/slide1.xml",
    `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="表"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="100" y="200"/><a:ext cx="6000000" cy="4000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>${options.properties ?? `<a:tblPr firstRow="1" lastRow="1" bandRow="1"><a:tableStyleId>${TABLE_STYLE_ID.toLowerCase()}</a:tableStyleId></a:tblPr>`}<a:tblGrid>${'<a:gridCol w="2000000"/>'.repeat(3)}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>`,
  );
  parts.set(
    "ppt/tableStyles.xml",
    `<a:tblStyleLst xmlns:a="${NS.drawing}" def="${TABLE_STYLE_ID}">${options.style ?? TABLE_STYLE_XML}</a:tblStyleLst>`,
  );
  options.mutate?.(parts);
  return zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}
const table = (bytes: Uint8Array) => {
  const result = importPptx(bytes);
  return { ...result, table: result.deck.slides[0]!.elements[0] as TableElement };
};
const run = (cell: TableElement["cells"][number]) => cell.text.paragraphs[0]!.inlines[0]!;

describe("PPTXに埋め込まれた表スタイル", () => {
  it("存在しないテーマ参照を背景や別の罫線へ読み替えず、欠落を診断する", async () => {
    const style = `<a:tblStyle styleId="${TABLE_STYLE_ID}" styleName="欠落"><a:wholeTbl><a:tcStyle><a:tcBdr><a:insideH><a:lnRef idx="1001"><a:srgbClr val="112233"/></a:lnRef></a:insideH></a:tcBdr><a:fillRef idx="999"><a:srgbClr val="445566"/></a:fillRef></a:tcStyle></a:wholeTbl></a:tblStyle>`;
    const result = table(await fixture({ style }));
    expect(result.diagnostics).toEqual([expect.objectContaining({ code: "missing-table-style-reference" })]);
    expect(result.table.cells[0]!.fill).toEqual({ kind: "none" });
    expect(result.table.cells[3]!.borders.top).toEqual({ kind: "none" });
  });
  it.each([0, 1])("塗り・罫線のテーマ参照%dを解決し、セルとして再編集・出力できる", async (idx) => {
    const reference = (name: string, color: string) => `<a:${name} idx="${idx}"><a:srgbClr val="${color}"/></a:${name}>`;
    const borders = ["left", "right", "top", "bottom", "insideH", "insideV"]
      .map((side) => `<a:${side}>${reference("lnRef", "AABBCC")}</a:${side}>`)
      .join("");
    const style = `<a:tblStyle styleId="${TABLE_STYLE_ID}" styleName="参照"><a:wholeTbl><a:tcStyle><a:tcBdr>${borders}</a:tcBdr>${reference("fillRef", "112233")}</a:tcStyle></a:wholeTbl></a:tblStyle>`;
    const result = table(
      await fixture({
        style,
        mutate: (parts) => {
          const themePath = "ppt/theme/theme1.xml";
          const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
          const line = `<a:ln w="38100">${fill}<a:prstDash val="dash"/></a:ln>`;
          parts.set(
            themePath,
            String(parts.get(themePath))
              .replace(/<a:fillStyleLst>[\s\S]*?<\/a:fillStyleLst>/, `<a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>`)
              .replace(/<a:lnStyleLst>[\s\S]*?<\/a:lnStyleLst>/, `<a:lnStyleLst>${line.repeat(3)}</a:lnStyleLst>`),
          );
        },
      }),
    );
    expect(result.diagnostics).toEqual([]);
    for (const cell of result.table.cells) {
      expect(cell.fill).toEqual(idx ? { kind: "solid", color: { kind: "rgb", value: "112233" } } : { kind: "none" });
      for (const border of Object.values(cell.borders))
        expect(border).toEqual(
          idx
            ? {
                kind: "solid",
                color: { kind: "rgb", value: "AABBCC" },
                width: 38100,
                dash: "dash",
              }
            : { kind: "none" },
        );
    }
    const exported = importPptx((await exportPptx(result.deck)).data);
    expect(exported.diagnostics).toEqual([]);
    expect((exported.deck.slides[0]!.elements[0] as TableElement).cells).toEqual(result.table.cells);
    const editor = new Editor(result.deck),
      before = editor.deck;
    expect(
      editor.transact({
        operations: setTableCellProps(editor.deck, result.table.id, result.table.cells[0]!.id, {
          fill: { kind: "solid", color: { kind: "rgb", value: "445566" } },
        }),
      }).ok,
    ).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
  });
  it("表全体・見出し・交互行・最終行を解決し、保存寸法と本文を保持する", async () => {
    const result = table(await fixture());
    expect(result.diagnostics).toEqual([]);
    expect(result.table.rows.map((r) => r.height)).toEqual([1000000, 1000000, 1000000, 1000000]);
    expect(result.table.cells.filter((c) => c.column === 0).map((c) => c.fill)).toEqual([
      { kind: "solid", color: { kind: "theme", value: "accent1" } },
      ...["E8EEF4", "FFFFFF", "DDEEFF"].map((value) => ({ kind: "solid", color: { kind: "rgb", value } })),
    ]);
    expect(run(result.table.cells[0]!)).toMatchObject({
      text: "セル",
      style: { bold: true, color: { kind: "theme", value: "lt1" }, fonts: { latin: { kind: "theme", value: "minor" } } },
    });
    expect(run(result.table.cells[9]!)).toMatchObject({ style: { italic: true, bold: false, color: { kind: "theme", value: "dk1" } } });
    expect(result.table.cells[4]!.borders.left).toMatchObject({ kind: "solid", width: 12700, color: { kind: "rgb", value: "445566" } });
  });
  it("定義のない組み込みのスタイルIDは、PowerPointの定義の雛形とアクセント色で解決する", async () => {
    const id = "{00A15C55-8517-42AA-B614-E9B94910E393}"; // Medium Style 2 - Accent 4
    const result = table(
      await fixture({ style: "", properties: `<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${id}</a:tableStyleId></a:tblPr>` }),
    );
    expect(result.diagnostics).toEqual([]);
    expect(result.table.cells.filter((c) => c.column === 0).map((c) => c.fill)).toEqual([
      { kind: "solid", color: { kind: "theme", value: "accent4" } },
      { kind: "solid", color: { kind: "theme", value: "accent4", transforms: [{ kind: "tint", value: 40000 }] } },
      { kind: "solid", color: { kind: "theme", value: "accent4", transforms: [{ kind: "tint", value: 20000 }] } },
      { kind: "solid", color: { kind: "theme", value: "accent4", transforms: [{ kind: "tint", value: 40000 }] } },
    ]);
    expect(run(result.table.cells[0]!)).toMatchObject({ style: { bold: true, color: { kind: "theme", value: "lt1" } } });
    expect(result.table.cells[4]!.borders.left).toMatchObject({ kind: "solid", width: 12700, color: { kind: "theme", value: "lt1" } });
  });
  it.each(["{2D5ABB26-0587-4C30-8999-92F81FD0307C}", "{00000000-0000-0000-0000-000000000000}"])(
    "雛形のない組み込みID・未知のID %s は直接書式だけを使って診断する",
    async (id) => {
      const result = table(
        await fixture({ style: "", properties: `<a:tblPr firstRow="1"><a:tableStyleId>${id}</a:tableStyleId></a:tblPr>` }),
      );
      expect(result.diagnostics.map((d) => d.code)).toEqual(["unsupported-table-style"]);
      expect(result.table.cells[0]!.fill).toEqual({ kind: "none" });
    },
  );
  it("組み込みの雛形は31個のIDを大文字小文字によらず引け、IDごとに1つのアクセント色だけを使う", async () => {
    const { BUILTIN_TABLE_STYLE_IDS, builtinTableStyleXml } = await import("./builtin-table-styles.ts");
    expect(BUILTIN_TABLE_STYLE_IDS).toHaveLength(31);
    for (const key of BUILTIN_TABLE_STYLE_IDS) {
      const xml = builtinTableStyleXml(key.toLowerCase())!;
      expect(xml).toContain(`styleId="${key}"`);
      const accents = new Set(xml.match(/accent\d/g) ?? []);
      expect(accents.size, key).toBeLessThanOrEqual(1);
    }
  });
  it("スタイル未指定なら挿入用のdefで既存表を塗り替えない", async () => {
    const result = table(await fixture({ properties: "<a:tblPr/>" }));
    expect(result.diagnostics).toEqual([]);
    expect(result.table.cells[0]!.fill).toEqual({ kind: "none" });
  });
  it("先頭行を無効にすると交互色を先頭から適用する", async () => {
    const result = table(
      await fixture({ properties: `<a:tblPr bandRow="1"><a:tableStyleId>${TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>` }),
    );
    expect(result.table.cells.filter((c) => c.column === 0).map((c) => c.fill)).toEqual(
      ["E8EEF4", "FFFFFF", "E8EEF4", "FFFFFF"].map((value) => ({ kind: "solid", color: { kind: "rgb", value } })),
    );
  });
  it("直接のnoFill・noBorder・段落・run書式をスタイルより優先する", async () => {
    const result = table(
      await fixture({
        cell: '<a:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr b="0" sz="2400"/></a:lvl1pPr></a:lstStyle><a:p><a:pPr><a:defRPr i="0"/></a:pPr><a:r><a:rPr><a:solidFill><a:srgbClr val="AABBCC"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>直接</a:t></a:r><a:endParaRPr b="0"/></a:p></a:txBody><a:tcPr><a:lnL><a:noFill/></a:lnL><a:noFill/></a:tcPr>',
      }),
    );
    expect(result.diagnostics).toEqual([]);
    expect(result.table.cells[0]!.fill).toEqual({ kind: "none" });
    expect(result.table.cells[0]!.borders.left).toEqual({ kind: "none" });
    expect(run(result.table.cells[0]!)).toMatchObject({
      style: {
        bold: false,
        italic: false,
        size: 2400,
        color: { kind: "rgb", value: "AABBCC" },
        fonts: { latin: { kind: "name", value: "Arial" } },
      },
    });
  });
  it("スタイル文字色はプレゼンテーション既定値より優先する", async () => {
    const mutate = (parts: Map<string, string | Uint8Array>) => {
      parts.set(
        "ppt/slideMasters/slideMaster1.xml",
        (parts.get("ppt/slideMasters/slideMaster1.xml") as string).replace(/<p:txStyles>[\s\S]*?<\/p:txStyles>/, ""),
      );
      parts.set(
        "ppt/presentation.xml",
        (parts.get("ppt/presentation.xml") as string).replace(
          "</p:presentation>",
          '<p:defaultTextStyle><a:defPPr><a:defRPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:defPPr></p:defaultTextStyle></p:presentation>',
        ),
      );
    };
    expect(run(table(await fixture({ mutate, properties: "<a:tblPr/>" })).table.cells[0]!).style.color).toEqual({
      kind: "rgb",
      value: "FF0000",
    });
    expect(run(table(await fixture({ mutate })).table.cells[0]!).style.color).toEqual({ kind: "theme", value: "lt1" });
  });
  it("複数行の結合セルは先頭行の書式へ近似したことを診断する", async () => {
    const result = table(
      await fixture({
        mutate(parts) {
          const rows = (parts.get("ppt/slides/slide1.xml") as string).split('<a:tr h="1000000">');
          rows[1] = rows[1]!.replace("<a:tc>", '<a:tc rowSpan="2">');
          rows[2] = rows[2]!.replace("<a:tc>", '<a:tc vMerge="1">').replace("<a:t>セル</a:t>", "<a:t/>");
          parts.set("ppt/slides/slide1.xml", rows.join('<a:tr h="1000000">'));
        },
      }),
    );
    expect(result.table.cells).toHaveLength(11);
    expect(result.table.cells[0]!.fill).toMatchObject({ color: { kind: "theme", value: "accent1" } });
    expect(result.diagnostics).toMatchObject([{ code: "approximated-merged-table-style" }]);
  });
  it("インライン定義のオン・オフ・継承を分ける", async () => {
    const inline = TABLE_STYLE_XML.replaceAll("a:tblStyle", "a:tableStyle").replace(
      '<a:tcTxStyle b="on">',
      '<a:tcTxStyle b="off" i="def">',
    );
    const result = table(await fixture({ properties: `<a:tblPr firstRow="1">${inline}</a:tblPr>` }));
    expect(result.diagnostics).toEqual([]);
    expect(run(result.table.cells[0]!).style.bold).toBe(false);
  });
  it("関連ファイルの任意の配置先を使い、同じIDでもデッキ間に値を流用しない", async () => {
    const result = table(
      await fixture({
        style: TABLE_STYLE_XML.replace('val="accent1"', 'val="accent2"'),
        mutate(parts) {
          parts.set("ppt/styles/custom.xml", parts.get("ppt/tableStyles.xml")!);
          parts.delete("ppt/tableStyles.xml");
          parts.set(
            "ppt/_rels/presentation.xml.rels",
            (parts.get("ppt/_rels/presentation.xml.rels") as string).replace('Target="tableStyles.xml"', 'Target="styles/custom.xml"'),
          );
          parts.set(
            "[Content_Types].xml",
            (parts.get("[Content_Types].xml") as string).replace("/ppt/tableStyles.xml", "/ppt/styles/custom.xml"),
          );
        },
      }),
    );
    expect(result.diagnostics).toEqual([]);
    expect(result.table.cells[0]!.fill).toMatchObject({ color: { kind: "theme", value: "accent2" } });
    expect(table(await fixture()).table.cells[0]!.fill).toMatchObject({ color: { kind: "theme", value: "accent1" } });
  });
  it("同じスタイルでもスライドごとのテーマ色割当を解決する", async () => {
    const result = importPptx(
      await fixture({
        mutate(parts) {
          parts.set(
            "ppt/slides/slide2.xml",
            (parts.get("ppt/slides/slide1.xml") as string).replace(
              "</p:sld>",
              '<p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent2" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr></p:sld>',
            ),
          );
          parts.set("ppt/slides/_rels/slide2.xml.rels", parts.get("ppt/slides/_rels/slide1.xml.rels")!);
          parts.set(
            "ppt/presentation.xml",
            (parts.get("ppt/presentation.xml") as string).replace("</p:sldIdLst>", '<p:sldId id="999" r:id="rId99"/></p:sldIdLst>'),
          );
          parts.set(
            "ppt/_rels/presentation.xml.rels",
            (parts.get("ppt/_rels/presentation.xml.rels") as string).replace(
              "</Relationships>",
              `<Relationship Id="rId99" Type="${NS.relationships}/slide" Target="slides/slide2.xml"/></Relationships>`,
            ),
          );
          parts.set(
            "[Content_Types].xml",
            (parts.get("[Content_Types].xml") as string).replace(
              "</Types>",
              '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>',
            ),
          );
        },
      }),
    );
    expect(result.diagnostics).toEqual([]);
    expect(result.deck.slides.map((s) => (s.elements[0] as TableElement).cells[0]!.fill)).toEqual(
      ["accent1", "accent2"].map((value) => ({ kind: "solid", color: { kind: "theme", value } })),
    );
  });
  it("重複IDは拒否し、未定義ID・列書式・効果は診断する", async () => {
    const duplicated = await fixture({ style: TABLE_STYLE_XML.repeat(2) });
    expect(() => table(duplicated)).toThrow(/table style ID/);
    expect(table(await fixture({ style: "" })).diagnostics).toMatchObject([{ code: "unsupported-table-style" }]);
    const result = table(
      await fixture({
        properties: `<a:tblPr firstCol="1"><a:tableStyleId>${TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>`,
        style: TABLE_STYLE_XML.replace("<a:tcStyle>", "<a:tcStyle><a:cell3D/>"),
      }),
    );
    expect(result.diagnostics.map((d) => d.code)).toEqual(
      expect.arrayContaining(["unsupported-table-style-region", "unsupported-table-style-effect"]),
    );
  });
  it("内側と外側の罫線を分け、直接の幅変更では色を引き継ぐ", async () => {
    const result = table(
      await fixture({
        style: TABLE_STYLE_XML.replace('<a:insideV><a:ln w="12700">', '<a:insideV><a:ln w="25400">'),
        cell: '<a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr><a:lnT w="38100"/></a:tcPr>',
      }),
    );
    expect(result.table.cells[0]!.borders).toMatchObject({
      left: { width: 12700 },
      right: { width: 25400 },
      top: { width: 38100, color: { value: "445566" } },
    });
  });
});

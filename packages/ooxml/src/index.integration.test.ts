import { moveLineEnd } from "@ptica/core/engine";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  degrees,
  Editor,
} from "@ptica/extension-office/model";
import type { ExportOptions } from "@ptica/ooxml";
import { XMLParser, XMLValidator } from "fast-xml-parser";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, exportPptxParts } from "../../../tests/fixtures/office-sdk.ts";

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47]); // 中身は検証しない

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "photo", kind: "image", mimeType: "image/png", uri: "memory:photo", pixelWidth: 4, pixelHeight: 4 });
  const link = createTextRun("リンク", { link: { url: "https://example.com/?a=1&b=2" }, underline: "single" });
  deck.slides.push(
    createSlide("slide-1", [
      createTextBox(
        "title",
        createFrame(914400, 457200, 10363200, 914400),
        createTextBody([
          createParagraph([createTextRun('日本語の<見出し> & "引用"', { size: 3600, bold: true })]),
          createParagraph([link, { type: "break", style: link.style }, createTextRun("2行目")], {
            bullet: { kind: "number", scheme: "arabicPeriod", startAt: 3 },
            lineSpacing: { kind: "percent", value: 90000 },
          }),
        ]),
      ),
      createShape(
        "box",
        "roundRect",
        { ...createFrame(914400, 1828800, 3657600, 1828800), rot: degrees(45), flipH: true },
        {
          adjustments: { adj: 10000 },
          fill: { kind: "solid", color: { kind: "rgb", value: "FF8800", alpha: 60000 } },
        },
      ),
      createGroup(
        "grp",
        [
          createLine("arrow", { x: 100, y: 100 }, { x: 0, y: 0 }, { arrow: true }),
          createImage("pic", "photo", createFrame(0, 200, 400, 400), { crop: { left: 10000, top: 0, right: 0, bottom: 5000 } }),
        ],
        { rot: degrees(10) },
      ),
    ]),
  );
  deck.slides.push(createSlide("slide-2", [createImage("pic2", "photo", createFrame(0, 0, 400, 400))]));
  return deck;
}

const options: ExportOptions = { resolveAsset: () => PNG };
const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "" });

it("自動調整の種類・縮小率・元の文字サイズをPPTXへ保存する", async () => {
  const deck = createEmptyDeck();
  const modes = [{ kind: "none" }, { kind: "resizeShape" }, { kind: "shrinkText", fontScale: 45000 }, { kind: "shrinkText" }] as const;
  for (const [i, autofit] of modes.entries()) {
    deck.slides.push(
      createSlide(`slide-${i}`, [
        createTextBox(
          `text-${i}`,
          createFrame(0, 0, 3000000, 1000000),
          createTextBody([createParagraph([createTextRun("自動調整", { size: 2800 })])], { autofit: { ...autofit }, wrap: false }),
        ),
      ]),
    );
  }
  const { data, diagnostics } = await exportPptxParts(deck);
  expect(data.get("ppt/slides/slide1.xml")).not.toMatch(/<(a:spAutoFit|a:normAutofit)/);
  for (const [i, xml] of ["<a:bodyPr", "<a:spAutoFit/>", '<a:normAutofit fontScale="45000"/>', "<a:normAutofit/>"].entries()) {
    expect(data.get(`ppt/slides/slide${i + 1}.xml`)).toContain(xml);
    expect(data.get(`ppt/slides/slide${i + 1}.xml`)).toContain('sz="2800"');
    expect(data.get(`ppt/slides/slide${i + 1}.xml`)).toContain('wrap="none"');
  }
  expect(diagnostics.map((d) => d.code)).toEqual(["autofit-not-computed"]);
});

const { data: parts, diagnostics } = await exportPptxParts(sampleDeck(), options);
const xmlParts = [...parts].filter((e): e is [string, string] => typeof e[1] === "string");
describe("exportPptxParts", () => {
  it("produces well-formed XML for every XML part", () => {
    for (const [path, xml] of xmlParts) expect(XMLValidator.validate(xml), path).toBe(true);
  });

  it("resolves every internal relationship target to an existing part", () => {
    for (const [path, xml] of xmlParts) {
      if (!path.endsWith(".rels")) continue;
      // "ppt/_rels/presentation.xml.rels" の基準ディレクトリは "ppt/"
      const baseDir = path.replace(/_rels\/[^/]*\.rels$/, "");
      for (const rel of [parser.parse(xml).Relationships.Relationship].flat()) {
        if (rel.TargetMode === "External") continue;
        const target = new URL(rel.Target, `file:///${baseDir}`).pathname.slice(1);
        expect(parts.has(target), `${path} -> ${rel.Target}`).toBe(true);
      }
    }
  });

  it("declares a content type for every part", () => {
    const types = parser.parse(parts.get("[Content_Types].xml") as string).Types;
    const overrides = new Set([types.Override].flat().map((o: { PartName: string }) => o.PartName.slice(1)));
    const defaults = new Set([types.Default].flat().map((d: { Extension: string }) => d.Extension));
    for (const path of parts.keys()) {
      if (path === "[Content_Types].xml") continue;
      expect(overrides.has(path) || defaults.has(path.slice(path.lastIndexOf(".") + 1)), path).toBe(true);
    }
  });

  it("stores each image asset once, even when used on several slides", () => {
    expect([...parts.keys()].filter((p) => p.startsWith("ppt/media/"))).toEqual(["ppt/media/image1.png"]);
    expect(parts.get("ppt/media/image1.png")).toEqual(PNG);
  });

  it("writes text with escaping, bullets, spacing, breaks and hyperlinks", () => {
    const slide = parts.get("ppt/slides/slide1.xml") as string;
    expect(slide).toContain('日本語の&lt;見出し&gt; &amp; "引用"');
    expect(slide).toContain('<a:buAutoNum type="arabicPeriod" startAt="3"/>');
    expect(slide).toContain('<a:lnSpc><a:spcPct val="90000"/></a:lnSpc>');
    expect(slide).toMatch(/<a:br><a:rPr [^>]*>.*?<\/a:rPr><\/a:br>/);
    expect(slide).toContain('<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/>');
    const rels = parts.get("ppt/slides/_rels/slide1.xml.rels") as string;
    const link = [parser.parse(rels).Relationships.Relationship].flat().find((r: { TargetMode?: string }) => r.TargetMode === "External");
    expect(link.Target).toBe("https://example.com/?a=1&b=2");
    // リンクは2つのRun（本文と改行）から参照されるが、リレーションシップは1つにまとめる。
    expect(slide.split(`<a:hlinkClick r:id="${link.Id}"/>`).length - 1).toBe(2);
  });

  it("writes shapes, lines and groups with explicit geometry", () => {
    const slide = parts.get("ppt/slides/slide1.xml") as string;
    expect(slide).toContain('<a:xfrm rot="2700000" flipH="1">');
    expect(slide).toContain('<a:gd name="adj" fmla="val 10000"/>');
    expect(slide).toContain('<a:srgbClr val="FF8800"><a:alpha val="60000"/></a:srgbClr>');
    expect(slide).toContain('<a:xfrm flipH="1" flipV="1"><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="line">');
    expect(slide).toContain('<a:tailEnd type="triangle" w="med" len="med"/>');
    expect(slide).toContain(
      '<a:xfrm rot="600000"><a:off x="0" y="0"/><a:ext cx="400" cy="600"/><a:chOff x="0" y="0"/><a:chExt cx="400" cy="600"/></a:xfrm>',
    );
    expect(slide).toContain('<a:srcRect l="10000" b="5000"/>');
  });

  it("発表者ノートの本文・改行・特殊文字とリレーションを出力する", async () => {
    const deck = sampleDeck();
    deck.slides[0]!.notes = "説明 & <確認>\n2行目 😀";
    const result = await exportPptxParts(deck, options);
    expect(result.diagnostics).toEqual([]);
    const xml = result.data.get("ppt/notesSlides/notesSlide1.xml") as string;
    expect(xml).toContain("説明 &amp; &lt;確認&gt;");
    expect(xml).toContain("2行目 😀");
    expect(result.data.get("ppt/notesSlides/_rels/notesSlide1.xml.rels")).toContain("notesMaster1.xml");
    expect(result.data.get("ppt/slides/_rels/slide1.xml.rels")).toContain("notesSlide1.xml");
    expect(result.data.get("ppt/presentation.xml")).toContain("p:notesMasterIdLst");
    expect((await exportPptx(deck, options)).data).toEqual((await exportPptx(deck, options)).data);
    deck.slides[0]!.notes = String.fromCharCode(0);
    await expect(exportPptx(deck, options)).rejects.toThrow(/must match pattern/);
  });

  it("楕円への接続はプリセットの8接続点に従った番号を出力する", async () => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createShape("a", "rect", createFrame(0, 0, 1000, 1000)),
        createShape("b", "ellipse", createFrame(2000, 0, 1000, 1000)),
      ]),
    );
    const editor = new Editor(deck);
    expect(editor.transact({ operations: addConnector(editor.deck, "line", "a", "b") }).ok).toBe(true);
    const xml = (await exportPptxParts(editor.deck)).data.get("ppt/slides/slide1.xml") as string;
    expect(xml).toContain('<a:stCxn id="2" idx="3"/>');
    expect(xml).toContain('<a:endCxn id="3" idx="2"/>');
  });

  it.each(["straightConnector1", "bentConnector3", "curvedConnector3"] as const)(
    "%s を接続先・調整値付きのネイティブコネクタで出力する",
    async (geometry) => {
      const deck = createEmptyDeck();
      deck.slides.push(
        createSlide("s", [
          createShape("a", "rect", createFrame(0, 0, 1000, 1000)),
          createShape("b", "ellipse", createFrame(3000, 2000, 1000, 1000)),
          {
            ...createLine("c", { x: 1500, y: 500 }, { x: 2500, y: 2500 }),
            geometry,
            adjustments: geometry === "straightConnector1" ? {} : { adj1: 70000 },
          },
        ]),
      );
      const editor = new Editor(deck);
      expect(editor.transact({ operations: moveLineEnd(editor.deck, "c", "start", { x: 1000, y: 500 }) }).ok).toBe(true);
      expect(editor.transact({ operations: moveLineEnd(editor.deck, "c", "end", { x: 3000, y: 2500 }) }).ok).toBe(true);
      const result = await exportPptxParts(editor.deck);
      expect(result.diagnostics).toEqual([]);
      const xml = result.data.get("ppt/slides/slide1.xml") as string;
      const connector = parser.parse(xml)["p:sld"]["p:cSld"]["p:spTree"]["p:cxnSp"];
      expect(connector["p:spPr"]["a:prstGeom"].prst).toBe(geometry);
      expect(connector["p:nvCxnSpPr"]["p:cNvCxnSpPr"]).toEqual({ "a:stCxn": { id: "2", idx: "3" }, "a:endCxn": { id: "3", idx: "2" } });
      if (geometry !== "straightConnector1")
        expect(connector["p:spPr"]["a:prstGeom"]["a:avLst"]["a:gd"]).toEqual({ name: "adj1", fmla: "val 70000" });
      expect((await exportPptx(editor.deck)).data).toEqual((await exportPptx(editor.deck)).data);
    },
  );

  it.each([false, true])("lineInvは上下反転%sを合成したlineで出力する", async (flipV) => {
    const deck = createEmptyDeck();
    const shape = createShape("inverse", "lineInv", { ...createFrame(1000, 2000, 3000, 4000), flipV, flipH: true, rot: 600000 });
    deck.slides.push(createSlide("s", [shape]));
    const result = await exportPptxParts(deck);
    const connector = parser.parse(result.data.get("ppt/slides/slide1.xml") as string)["p:sld"]["p:cSld"]["p:spTree"]["p:cxnSp"];
    expect(connector["p:spPr"]["a:prstGeom"].prst).toBe("line");
    const xfrm = connector["p:spPr"]["a:xfrm"];
    expect(xfrm.flipV === "1").toBe(!flipV);
    expect(xfrm.flipH).toBe("1");
    expect(xfrm.rot).toBe("600000");
    expect(shape.frame.flipV).toBe(flipV);
    expect(result.diagnostics).toEqual([]);
    expect((await exportPptx(deck)).data).toEqual((await exportPptx(deck)).data);
  });
  it("reports unsupported features as warnings", async () => {
    expect(diagnostics).toEqual([]);
    const deck = sampleDeck();
    deck.slides[0]!.notes = "メモ";
    // 画像の役割はプレースホルダーにしない。
    deck.slides[1]!.elements[0]!.role = "body";
    const result = await exportPptxParts(deck, options);
    expect(result.diagnostics.map((d) => d.code)).toEqual(["role-not-exported"]);
    expect(result.diagnostics[0]!.path).toEqual(["slides", 1, "elements", 0, "role"]);
  });

  it("置き換わりうるフォントを診断し、文書のフォント名はそのまま書き出す", async () => {
    const deck = createEmptyDeck();
    const run = (text: string, latin: string) =>
      createTextRun(text, { fonts: { latin: { kind: "name", value: latin }, eastAsian: { kind: "theme", value: "minor" } } });
    deck.slides.push(
      createSlide("s1", [
        createTextBox(
          "t1",
          createFrame(0, 0, 100000, 100000),
          createTextBody([createParagraph([run("a", "Company Font"), run("b", "Segoe UI")])]),
        ),
      ]),
    );
    const result = await exportPptxParts(deck);
    expect(result.diagnostics.map((d) => [d.code, (d as { font?: string }).font])).toEqual([
      ["font-not-in-catalog", "Company Font"],
      ["font-not-bundled", "Segoe UI"],
    ]);
    expect(result.data.get("ppt/slides/slide1.xml")).toContain('typeface="Company Font"');
    // 想定する環境や一覧はホストが渡せる。false で診断しない。
    expect((await exportPptxParts(deck, { fonts: { targets: ["windows"] } })).diagnostics.map((d) => d.code)).toEqual([
      "font-not-in-catalog",
    ]);
    expect((await exportPptxParts(deck, { fonts: false })).diagnostics).toEqual([]);
  });
});

describe("placeholders", () => {
  const text = (id: string, role: "title" | "subtitle" | "body" | "none", y = 0) =>
    createTextBox(id, createFrame(0, y, 1000000, 500000), createTextBody([createParagraph([createTextRun(id)])]), { role });
  const parts = async (...slides: ReturnType<typeof createSlide>[]) => {
    const deck = createEmptyDeck();
    deck.slides.push(...slides);
    return await exportPptxParts(deck);
  };
  const xml = (result: Awaited<ReturnType<typeof exportPptxParts>>, path: string) => result.data.get(path) as string;

  it("役割のない文書は白紙のレイアウト1つだけを出力する", async () => {
    const result = await parts(createSlide("s", [text("a", "none")]));
    expect([...result.data.keys()].filter((p) => p.startsWith("ppt/slideLayouts/") && p.endsWith(".xml"))).toEqual([
      "ppt/slideLayouts/slideLayout1.xml",
    ]);
    expect(xml(result, "ppt/slideMasters/slideMaster1.xml")).not.toContain("<p:ph");
    expect(xml(result, "ppt/slides/slide1.xml")).not.toContain("<p:ph");
  });

  it("タイトルと本文をプレースホルダーにし、対応するレイアウトを参照する", async () => {
    const result = await parts(
      createSlide("cover", [text("t", "title"), text("st", "subtitle", 600000)]),
      createSlide("content", [text("t2", "title"), text("b1", "body", 600000), text("b2", "body", 1200000)]),
      createSlide("plain", [text("p", "none")]),
      createSlide("heading", [text("t3", "title")]),
    );
    expect(result.diagnostics).toEqual([]);
    const cover = xml(result, "ppt/slides/slide1.xml");
    expect(cover).toContain('<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr>');
    expect(cover).toContain('<p:ph type="subTitle" idx="1"/>');
    // プレースホルダーはテキストボックスにせず、自動調整の「なし」を明示する。
    expect(cover).not.toContain('txBox="1"');
    expect(cover).toContain("<a:noAutofit/>");
    const content = xml(result, "ppt/slides/slide2.xml");
    expect(content).toContain('<p:ph type="title"/>');
    expect(content).toContain('<p:ph type="body" idx="1"/>');
    expect(content).toContain('<p:ph type="body" idx="2"/>');
    // 白紙・タイトルスライド・タイトルと本文・タイトルのみの順に、使われたものだけを出力する。
    const layoutOf = (n: number) => xml(result, `ppt/slides/_rels/slide${n}.xml.rels`).match(/slideLayout(\d)\.xml/)![1];
    expect([1, 2, 3, 4].map(layoutOf)).toEqual(["2", "3", "1", "4"]);
    expect(xml(result, "ppt/slideLayouts/slideLayout2.xml")).toContain('type="title"');
    expect(xml(result, "ppt/slideLayouts/slideLayout3.xml")).toContain('type="obj"');
    expect(xml(result, "ppt/slideLayouts/slideLayout4.xml")).toContain('type="titleOnly"');
    const master = xml(result, "ppt/slideMasters/slideMaster1.xml");
    expect(master.match(/<p:sldLayoutId /g)).toHaveLength(4);
    expect(master).toContain('<p:ph type="title"/>');
    const masterRels = xml(result, "ppt/slideMasters/_rels/slideMaster1.xml.rels");
    expect(masterRels).toContain('Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"');
  });

  it("グループ内・2つ目のタイトル・文字のない図形は通常の図形にして診断する", async () => {
    const group = createGroup("g", [text("inner", "body"), text("other", "none", 600000)]);
    const line = createLine("l", { x: 0, y: 0 }, { x: 100000, y: 0 }, { role: "body" });
    const result = await parts(createSlide("s", [text("t1", "title"), text("t2", "title", 600000), group, line]));
    expect(result.diagnostics.map((d) => [d.code, d.path.join(".")])).toEqual([
      ["multiple-titles", "slides.0"],
      ["role-not-exported", "slides.0.elements.1.role"],
      ["role-not-exported", "slides.0.elements.2.children.0.role"],
      ["role-not-exported", "slides.0.elements.3.role"],
    ]);
    const slide = xml(result, "ppt/slides/slide1.xml");
    expect(slide.match(/<p:ph /g)).toHaveLength(1);
    expect(xml(result, "ppt/slides/_rels/slide1.xml.rels")).toContain("slideLayout2.xml");
  });
});

describe("exportPptx", () => {
  it("圧縮済みの画像は再圧縮せずに格納し、XMLは圧縮する", async () => {
    const methods: Record<string, number> = {};
    unzipSync((await exportPptx(sampleDeck(), options)).data, {
      filter: (file) => {
        methods[file.name] = file.compression;
        return false;
      },
    });
    expect(methods["ppt/media/image1.png"]).toBe(0);
    expect(methods["ppt/slides/slide1.xml"]).toBe(8);
    expect(methods["[Content_Types].xml"]).toBe(8);
  });

  it("is deterministic and starts with [Content_Types].xml", async () => {
    const a = (await exportPptx(sampleDeck(), options)).data;
    const b = (await exportPptx(sampleDeck(), options)).data;
    expect(a).toEqual(b);
    const files = unzipSync(a);
    expect(Object.keys(files)[0]).toBe("[Content_Types].xml");
    expect(strFromU8(files["docProps/app.xml"]!)).toContain("<Slides>2</Slides>");
  });

  it("rejects invalid documents with the message of the first error", async () => {
    const deck = sampleDeck();
    deck.slides[1]!.id = "slide-1";
    await expect(exportPptx(deck, options)).rejects.toThrow("Duplicate ID: slide-1");
  });

  it("requires the data of the images that the document uses", async () => {
    await expect(exportPptx(sampleDeck())).rejects.toThrow("Image data is missing: photo");
  });
});

describe("編集可能な結合表の出力", () => {
  it("新規表の空セルにも透明背景・ヘッダーの薄いグレーと太字を出力する", async () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 6000000, 1200000), 2, 2)]));
    const result = await exportPptxParts(deck);
    expect(result.diagnostics).toEqual([]);
    const xml = result.data.get("ppt/slides/slide1.xml") as string;
    const table = parser.parse(xml)["p:sld"]["p:cSld"]["p:spTree"]["p:graphicFrame"]["a:graphic"]["a:graphicData"]["a:tbl"];
    for (const [row, tr] of table["a:tr"].entries()) {
      expect(tr.h).toBe("600000");
      for (const tc of tr["a:tc"]) {
        expect(tc["a:txBody"]["a:p"]["a:endParaRPr"]).toMatchObject({ sz: "1800", b: row === 0 ? "1" : "0" });
        if (row === 0) expect(tc["a:tcPr"]["a:solidFill"]["a:srgbClr"].val).toBe("E8E8E8");
        else expect(tc["a:tcPr"]).toHaveProperty("a:noFill");
      }
    }
  });
  it("全格子の結合属性・寸法・本文・余白を保存する", async () => {
    const { tableDeck } = await import("../examples/table-deck.ts");
    const deck = tableDeck();
    const result = await exportPptxParts(deck);
    expect(result.diagnostics).toEqual([]);
    const xml = result.data.get("ppt/slides/slide3.xml") as string;
    const graphic = parser.parse(xml)["p:sld"]["p:cSld"]["p:spTree"]["p:graphicFrame"];
    const table = graphic["a:graphic"]["a:graphicData"]["a:tbl"];
    const rows = table["a:tr"];
    expect(rows).toHaveLength(4);
    for (const row of rows) expect(row["a:tc"]).toHaveLength(4);
    const a = rows[0]["a:tc"][0],
      b = rows[0]["a:tc"][1],
      c = rows[1]["a:tc"][0],
      d = rows[1]["a:tc"][1];
    expect([a.gridSpan, a.rowSpan, a.hMerge, a.vMerge]).toEqual(["2", "2", undefined, undefined]);
    expect([b.gridSpan, b.rowSpan, b.hMerge, b.vMerge]).toEqual([undefined, "2", "1", undefined]);
    expect([c.gridSpan, c.rowSpan, c.hMerge, c.vMerge]).toEqual(["2", undefined, undefined, "1"]);
    expect([d.gridSpan, d.rowSpan, d.hMerge, d.vMerge]).toEqual([undefined, undefined, "1", "1"]);
    expect(xml.match(/結合セル 日本語/g)).toHaveLength(1);
    expect(a["a:tcPr"].marL).toBe("91440");
    expect(a["a:tcPr"].anchor).toBe("ctr");
    expect(a["a:txBody"]["a:bodyPr"].lIns).toBe("0");
    expect(table["a:tblGrid"]["a:gridCol"].map((col: { w: string }) => Number(col.w))).toEqual([2514600, 2514600, 2514600, 2514600]);
    expect(rows.map((row: { h: string }) => Number(row.h))).toEqual([1143000, 1143000, 1143000, 1143000]);
    expect((await exportPptx(deck)).data).toEqual((await exportPptx(deck)).data);
  });
});

it("自動配置は解決済みの枠を出力し、再配置の制約を引き継がないことを診断する", async () => {
  const deck = createEmptyDeck();
  deck.slides.push({
    ...createSlide("s", [createShape("box", "rect", createFrame(12700, 25400, 38100, 50800))]),
    layout: { type: "element", elementId: "box", width: 38100, height: 50800 },
  });
  const result = await exportPptxParts(deck);
  expect(result.diagnostics.map((d) => d.code)).toEqual(["layout-not-exported"]);
  const xml = result.data.get("ppt/slides/slide1.xml") as string;
  expect(xml).toContain('<a:off x="12700" y="25400"/>');
  expect(xml).toContain('<a:ext cx="38100" cy="50800"/>');
  expect((await exportPptx(deck)).data).toEqual((await exportPptx(deck)).data);
});

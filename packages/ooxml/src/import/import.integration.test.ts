import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { strToU8, Zip, ZipDeflate, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptxParts } from "../../../../tests/fixtures/office-sdk.ts";
import { PptxArchive } from "./archive.ts";
import { ImportDiagnostics, PptxImportError } from "./diagnostics.ts";
import { openPptxPackage } from "./index.ts";
import { importLimits } from "./limits.ts";
import { targetPart } from "./paths.ts";
import { children, elements, NS, readXml, transitionalName, transitionalValue } from "./xml.ts";

const zip = (parts: Record<string, string | Uint8Array>, level: 0 | 6 = 6) =>
  zipSync(Object.fromEntries(Object.entries(parts).map(([name, data]) => [name, typeof data === "string" ? strToU8(data) : data])), {
    level,
  });
const header = (bytes: Uint8Array) => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const central = view.getUint32(bytes.length - 6, true);
  const start = 30 + view.getUint16(26, true) + view.getUint16(28, true);
  return { view, central, start };
};
async function parts(): Promise<Record<string, string | Uint8Array>> {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("one"), createSlide("two"));
  return Object.fromEntries((await exportPptxParts(deck)).data);
}
const context = (options = {}) => ({ limits: importLimits(options), diagnostics: new ImportDiagnostics(100), nodes: 0 });
const xml = (value: string, ctx = context()) => readXml(strToU8(value), "part.xml", ctx);

describe("ZIP索引と展開", () => {
  it("空のDEFLATEストリームを持つディレクトリを部品として数えない", () => {
    const archive = new PptxArchive(zip({ "folder/": new Uint8Array(), "folder/a.xml": "<a/>" }));
    expect(archive.names()).toEqual(["folder/a.xml"]);
    expect(archive.read("folder/a.xml")).toEqual(strToU8("<a/>"));
  });

  it("入力を変更せず必要な部品を一度だけ展開する", () => {
    const bytes = zip({ "a.xml": "<a/>", "media.bin": new Uint8Array(10000) });
    const original = bytes.slice();
    const archive = new PptxArchive(bytes);
    const first = archive.read("a.xml");
    expect(first).toEqual(strToU8("<a/>"));
    expect(archive.read("A.XML")).toBe(first);
    expect(archive.stats.reads).toBe(1);
    expect(archive.stats.expandedBytes).toBe(4);
    expect(bytes).toEqual(original);
  });

  it("データ記述子を持つストリーミングZIPを読む", () => {
    const chunks: Uint8Array[] = [];
    const stream = new Zip((error, data) => {
      if (error) throw error;
      chunks.push(data);
    });
    const file = new ZipDeflate("a.xml");
    stream.add(file);
    file.push(strToU8("<a>hello</a>"), true);
    stream.end();
    const bytes = new Uint8Array(chunks.reduce((sum, chunk) => sum + chunk.length, 0));
    let offset = 0;
    for (const chunk of chunks) {
      bytes.set(chunk, offset);
      offset += chunk.length;
    }
    expect(new PptxArchive(bytes).read("a.xml")).toEqual(strToU8("<a>hello</a>"));
  });

  it("小さく偽装した宣言サイズを信用せず、全入力を展開する前に止まる", () => {
    const bytes = zip({ "bomb.xml": new Uint8Array(5 * 1024 * 1024) });
    const { view, central } = header(bytes);
    view.setUint32(22, 256, true);
    view.setUint32(central + 24, 256, true);
    const archive = new PptxArchive(bytes, { expandedBytes: 512 });
    expect(() => archive.read("bomb.xml")).toThrow(/actual expanded size/);
    expect(archive.stats.compressedBytesFed).toBeLessThan(view.getUint32(central + 20, true));
    const fed = archive.stats.compressedBytesFed;
    expect(() => archive.read("bomb.xml")).toThrow(/actual expanded size/);
    expect(archive.stats.compressedBytesFed).toBe(fed);
  });

  it("CRCの不一致・局所ヘッダーの不一致・終端の欠落を拒否する", () => {
    const bytes = zip({ "a.xml": "<a/>" }, 0);
    const corrupt = bytes.slice();
    corrupt[header(corrupt).start]! ^= 1;
    expect(() => new PptxArchive(corrupt).read("a.xml")).toThrow(/CRC/);
    const mismatch = bytes.slice();
    header(mismatch).view.setUint32(22, 9, true);
    expect(() => new PptxArchive(mismatch)).toThrow(/differs between headers/);
    expect(() => new PptxArchive(bytes.subarray(0, bytes.length - 1))).toThrow(/end of central directory/);
  });

  it.each(["../a.xml", "/a.xml", "a\\b.xml", "a//b.xml", "a/%2f.xml", "a/%2e%2e/b.xml"])("不正な部品名 %s を拒否する", (name) => {
    expect(() => new PptxArchive(zip({ [name]: "a" }))).toThrow(PptxImportError);
  });

  it("大文字小文字とURIエスケープによる重複を拒否する", () => {
    for (const name of ["A.XML", "%61.xml"]) expect(() => new PptxArchive(zip({ "a.xml": "a", [name]: "b" }))).toThrow(/Duplicate/);
  });

  it("宣言量・圧縮量・件数の上限と不正オプションを検査する", () => {
    const bytes = zip({ a: "12345", b: "12345" });
    for (const options of [{ compressedBytes: 1 }, { expandedBytes: 9 }, { files: 1 }, { files: 0 }, { xmlNodes: NaN }, { xmlDepth: 257 }])
      expect(() => new PptxArchive(bytes, options)).toThrow(PptxImportError);
    const archive = new PptxArchive(bytes);
    expect(() => archive.read("a", 4)).toThrow(/exceeds the limit/);
  });

  it("暗号化・ZIP64・未対応圧縮を識別する", () => {
    expect(() => new PptxArchive(new Uint8Array([0xd0, 0xcf]))).toThrow(/Encrypted/);
    for (const [offset, value] of [
      [8, 1],
      [10, 99],
      [20, 0xffffffff],
    ]) {
      const bytes = zip({ a: "a" });
      const { view, central } = header(bytes);
      if (offset === 20) view.setUint32(central + offset!, value!, true);
      else view.setUint16(central + offset!, value!, true);
      expect(() => new PptxArchive(bytes)).toThrow(/not supported/);
    }
  });
});

describe("XMLと互換分岐", () => {
  it("名前空間と文字を保持し、同名の未知要素を混同しない", () => {
    const root = xml(
      `<p:x xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><a:t> 001 &#x65e5;&amp;#65;<![CDATA[&#65;]]></a:t><a:t xmlns:a="urn:other"/></p:x>`,
    );
    expect(children(root, NS.drawing, "t")).toHaveLength(1);
    expect(elements(root)[0]!.children.join("")).toBe(" 001 日&#65;&#65;");
  });

  it("Requiresの名前空間を解決し、最初に対応するChoiceだけを選ぶ", () => {
    const ctx = context();
    const root = xml(
      `<p:x xmlns:p="${NS.presentation}" xmlns:mc="${NS.compatibility}" xmlns:x="urn:unknown"><mc:AlternateContent><mc:Choice Requires="x"><p:bad/></mc:Choice><mc:Choice xmlns:y="${NS.drawing}" Requires="p y"><p:first/></mc:Choice><mc:Choice Requires="p"><p:second/></mc:Choice><mc:Fallback><p:fallback/></mc:Fallback></mc:AlternateContent></p:x>`,
      ctx,
    );
    expect(elements(root).map((node) => node.name)).toEqual(["first"]);
    expect(ctx.diagnostics.items).toEqual([]);
  });

  it("未対応ならFallbackを一度使い、代替もないときは欠損を返す", () => {
    const ctx = context();
    const root = xml(
      `<p:x xmlns:p="${NS.presentation}" xmlns:mc="${NS.compatibility}" xmlns:x="urn:unknown"><mc:AlternateContent><mc:Choice Requires="x"><p:bad/></mc:Choice><mc:Fallback><p:fallback/></mc:Fallback></mc:AlternateContent><mc:AlternateContent><mc:Choice Requires="x"><p:bad/></mc:Choice></mc:AlternateContent></p:x>`,
      ctx,
    );
    expect(elements(root).map((node) => node.name)).toEqual(["fallback"]);
    expect(ctx.diagnostics.items.map((diagnostic) => diagnostic.action)).toEqual(["approximated", "missing"]);
  });

  it("不正な分岐や未対応の必須拡張を拒否する", () => {
    for (const body of [
      "<mc:Choice/>",
      '<mc:AlternateContent><mc:Choice Requires="unknown"/></mc:AlternateContent>',
      `<mc:AlternateContent xmlns="${NS.presentation}"><mc:Choice Requires=" "/></mc:AlternateContent>`,
      "<mc:AlternateContent><mc:Fallback/></mc:AlternateContent>",
      '<p:t mc:MustUnderstand="q"/>',
    ]) {
      expect(() => xml(`<p:x xmlns:p="${NS.presentation}" xmlns:mc="${NS.compatibility}" xmlns:q="urn:unknown">${body}</p:x>`)).toThrow(
        PptxImportError,
      );
    }
  });

  it("DTD・破損XML・深さ・累積ノード数・XMLサイズを検査する", () => {
    expect(() => xml('<!DOCTYPE r SYSTEM "https://example.com/x"><r/>')).toThrow(/DTD/);
    expect(() => xml("<r><x></r>")).toThrow(/XML/);
    expect(() => xml("<r><x><y/></x></r>", context({ xmlDepth: 2 }))).toThrow(/XML depth/);
    const ctx = context({ xmlNodes: 3 });
    xml("<r><a/></r>", ctx);
    expect(() => xml("<r><a/></r>", ctx)).toThrow(/total number of XML nodes/);
    expect(() => xml("<r/>", context({ xmlPartBytes: 3 }))).toThrow(/XML part size/);
  });

  it("UTF-16を読み、不正なUTF-8を代替文字に置き換えない", () => {
    const text = '<?xml version="1.0" encoding="UTF-16"?><r>日本語</r>';
    for (const littleEndian of [true, false]) {
      const bytes = new Uint8Array(2 + text.length * 2);
      bytes.set(littleEndian ? [0xff, 0xfe] : [0xfe, 0xff]);
      const view = new DataView(bytes.buffer);
      for (let i = 0; i < text.length; i++) view.setUint16(2 + i * 2, text.charCodeAt(i), littleEndian);
      expect(readXml(bytes, "utf16.xml", context()).children).toEqual(["日本語"]);
    }
    expect(() => readXml(new Uint8Array([60, 114, 62, 0xc0, 0xaf, 60, 47, 114, 62]), "bad.xml", context())).toThrow(/UTF-8/);
  });
});

describe("部品参照とpresentation", () => {
  it("任意の部品名とスライド順序を使い、共有部品を一度だけ読む", async () => {
    const files = await parts();
    files["data/book.xml"] =
      `<p:presentation xmlns:p="${NS.presentation}" xmlns:r="${NS.relationships}"><p:sldIdLst><p:sldId id="257" r:id="second"/><p:sldId id="256" r:id="first"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`;
    files["data/_rels/book.xml.rels"] =
      `<Relationships xmlns="${NS.packageRelationships}"><Relationship Id="first" Type="${NS.relationships}/slide" Target="../pages/renamed%20one.xml"/><Relationship Id="second" Type="${NS.relationships}/slide" Target="/ppt/slides/slide2.xml"/></Relationships>`;
    files["pages/renamed one.xml"] = files["ppt/slides/slide1.xml"]!;
    files["pages/_rels/renamed one.xml.rels"] = (files["ppt/slides/_rels/slide1.xml.rels"] as string).replace(
      "../slideLayouts/",
      "../ppt/slideLayouts/",
    );
    files["_rels/.rels"] = (files["_rels/.rels"] as string).replace("ppt/presentation.xml", "data/book.xml");
    files["[Content_Types].xml"] = (files["[Content_Types].xml"] as string)
      .replace("/ppt/presentation.xml", "/data/book.xml")
      .replace("/ppt/slides/slide1.xml", "/pages/renamed%20one.xml");
    delete files["ppt/presentation.xml"];
    delete files["ppt/_rels/presentation.xml.rels"];
    delete files["ppt/slides/slide1.xml"];
    delete files["ppt/slides/_rels/slide1.xml.rels"];
    files["unused.xml"] = "壊れた未使用XML";
    const pkg = openPptxPackage(zip(files));
    expect(pkg.slides.map((slide) => slide.part)).toEqual(["ppt/slides/slide2.xml", "pages/renamed one.xml"]);
    expect(pkg.slideSize).toEqual({ cx: 12192000, cy: 6858000 });
    expect(pkg.metadataParts.filter((name) => name.includes("slideMaster"))).toHaveLength(1);
    const reads = pkg.archive.stats.reads;
    const parses = pkg.stats.xmlParses;
    expect(pkg.xml(pkg.slides[0]!.part)).toBe(pkg.xml(pkg.slides[0]!.part));
    pkg.relationships(pkg.slides[0]!.part);
    expect(pkg.archive.stats.reads).toBe(reads);
    expect(pkg.stats.xmlParses).toBe(parses);
  });

  it("外部参照を取得せず保持し、画像欠落は構造部品の欠落と区別する", async () => {
    const files = await parts();
    const path = "ppt/slides/_rels/slide1.xml.rels";
    files[path] = (files[path] as string).replace(
      "</Relationships>",
      `<Relationship Id="external" Type="${NS.relationships}/image" Target="https://example.invalid/picture.png" TargetMode="External"/><Relationship Id="missing" Type="${NS.relationships}/image" Target="../media/missing.png"/></Relationships>`,
    );
    const pkg = openPptxPackage(zip(files));
    expect(pkg.relationships("ppt/slides/slide1.xml").get("external")).toMatchObject({
      target: "https://example.invalid/picture.png",
      external: true,
    });
    expect(pkg.diagnostics.items).toMatchObject([{ code: "missing-media", source: { part: path } }]);
    delete files["ppt/slideLayouts/slideLayout1.xml"];
    expect(() => openPptxPackage(zip(files))).toThrow(/Missing required part/);
  });

  it("パッケージ外への参照と曖昧なURIを拒否する", () => {
    expect(targetPart("ppt/slides/s.xml", "../media/a%20b.png")).toBe("ppt/media/a b.png");
    for (const target of ["../../../a.xml", "https://example.com/a", "//host/a", "../%2e%2e/a", "a%2fb.xml", "a.xml#x", "a.xml?q=x"])
      expect(() => targetPart("ppt/slides/s.xml", target)).toThrow(PptxImportError);
  });

  it("参照IDの重複・必須部品の欠落・偽の名前空間を拒否する", async () => {
    const missing = await parts();
    delete missing["ppt/slides/slide1.xml"];
    expect(() => openPptxPackage(zip(missing))).toThrow(/Missing required part/);
    const duplicate = await parts();
    duplicate["_rels/.rels"] = (duplicate["_rels/.rels"] as string).replace('Id="rId2"', 'Id="rId1"');
    expect(() => openPptxPackage(zip(duplicate))).toThrow(/Duplicate/);
    const wrong = await parts();
    wrong["ppt/presentation.xml"] = (wrong["ppt/presentation.xml"] as string).replace(NS.presentation, "urn:unknown");
    expect(() => openPptxPackage(zip(wrong))).toThrow(/root element/);
  });

  it("Strictの名前空間はTransitionalへ読み替え、通常PPTX以外のContentTypeは拒否する", async () => {
    const strict = await parts();
    strict["ppt/presentation.xml"] = (strict["ppt/presentation.xml"] as string).replace(
      NS.presentation,
      "http://purl.oclc.org/ooxml/presentationml/main",
    );
    const pkg = openPptxPackage(zip(strict));
    expect(pkg.strict).toBe(true);
    expect(pkg.slides).toHaveLength(2);
    const macro = await parts();
    macro["[Content_Types].xml"] = (macro["[Content_Types].xml"] as string).replace(
      "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
      "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
    );
    expect(() => openPptxPackage(zip(macro))).toThrow(/content type does not match/);
  });
});

it("counts repeated diagnostics and stops collecting them at the limit", () => {
  const diagnostics = new ImportDiagnostics(2);
  for (let i = 0; i < 10; i++) diagnostics.add("missing", "欠落", { part: "a.xml" }, "missing");
  diagnostics.add("other", "省略", { part: "b.xml" }, "omitted");
  diagnostics.add("third", "省略", { part: "c.xml" }, "omitted");
  expect(diagnostics.items).toHaveLength(2);
  expect(diagnostics.items.map((item) => [item.code, item.count])).toEqual([
    ["missing", 10],
    ["diagnostics-truncated", 2],
  ]);
});

it("Strictの百分率・単位つきの長さ・関係の種類をTransitionalの表し方にする", () => {
  expect(transitionalName("http://purl.oclc.org/ooxml/drawingml/main")).toBe(NS.drawing);
  expect(transitionalName("http://purl.oclc.org/ooxml/officeDocument/relationships/slide")).toBe(`${NS.relationships}/slide`);
  expect(transitionalName(NS.drawing)).toBeUndefined();
  expect(["50%", "-12.5%", "1in", "2.54cm", "72pt", "10mm", "12345", "true"].map(transitionalValue)).toEqual([
    "50000",
    "-12500",
    "914400",
    "914400",
    "914400",
    "360000",
    "12345",
    "true",
  ]);
  const strict = xml(
    `<p:sld xmlns:p="http://purl.oclc.org/ooxml/presentationml/main" xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><a:off x="1in" y="72pt"/><a:blip r:embed="rId1"/><a:spcPct val="90%"/><a:tcPr marL="0.1in" marR="0.1in" marT="0.05in" marB="0.05in"/><p:cNvPr id="2" name="50%" descr="1in" title="72pt"/><a:latin typeface="10mm"/></p:sld>`,
  );
  expect(strict.namespace).toBe(NS.presentation);
  expect(elements(strict).map((n) => [n.namespace, n.attributes])).toEqual([
    [NS.drawing, { x: "914400", y: "914400" }],
    [NS.drawing, { [`{${NS.relationships}}embed`]: "rId1" }],
    [NS.drawing, { val: "90000" }],
    [NS.drawing, { marL: "91440", marR: "91440", marT: "45720", marB: "45720" }],
    [NS.presentation, { id: "2", name: "50%", descr: "1in", title: "72pt" }],
    [NS.drawing, { typeface: "10mm" }],
  ]);
});

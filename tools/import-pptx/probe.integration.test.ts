import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { manifest, verifyBytes, verifyInventory } from "./fixtures.ts";
import { generate } from "./generate.ts";
import { assertBudget, distribution } from "./metrics.ts";
import { extract, LIMITS, probe } from "./probe.ts";
import { NS, parseCompact, parseSaxes, parseXml, textOf, walk } from "./xml.ts";

describe.each([
  ["saxes", parseSaxes],
  ["fast-xml-parserの順序保持", parseXml],
] as const)("%s", (_, parse) => {
  it("図形の重なり順とrun・改行の交互の順序を保持する", () => {
    const root = parse(
      `<p:spTree xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:sp/><p:pic/><p:sp><a:r/><a:br/><a:r/></p:sp></p:spTree>`,
    );
    expect(root.children.filter((child) => typeof child !== "string").map((child) => child.name)).toEqual(["sp", "pic", "sp"]);
    expect([...walk(root)].map((node) => node.name)).toEqual(["spTree", "sp", "pic", "sp", "r", "br", "r"]);
  });
  it("空白・先頭ゼロ・数値文字参照・CDATAを区別し、二重復号しない", () => {
    const root = parse('<p n="001" ref="&#65;"> 001 &amp;#65; &#x65e5;&#26085;<![CDATA[&#65;]]> </p>');
    expect(root.attributes).toEqual({ n: "001", ref: "A" });
    expect(textOf(root)).toBe(" 001 &#65; 日日&#65; ");
  });
  it("接頭辞の付け替え・既定名前空間・局所的な上書きを区別する", () => {
    const root = parse(
      `<root xmlns="${NS.presentation}" xmlns:a="${NS.drawing}" xmlns:r="${NS.relationships}"><a:t r:id="r1" id="1"/><a:t xmlns:a="urn:unknown"/><t xmlns=""/></root>`,
    );
    const nodes = [...walk(root)];
    expect(nodes.map((node) => node.namespace)).toEqual([NS.presentation, NS.drawing, "urn:unknown", ""]);
    expect(nodes[1]!.attributes).toEqual({ [`{${NS.relationships}}id`]: "r1", id: "1" });
  });
  it("不正XML・未宣言の名前空間・DTD・深すぎるXMLを拒否する", () => {
    for (const xml of [
      "<r><x></r>",
      "<q:r/>",
      '<!DOCTYPE r [<!ENTITY x "abc">]><r>&x;</r>',
      `${"<r>".repeat(70)}${"</r>".repeat(70)}`,
      "<r>&#0;</r>",
    ]) {
      expect(() => parse(xml)).toThrow();
    }
  });
});

it("通常のオブジェクト化では交互に並ぶ図形の順序が失われる", () => {
  const result = parseCompact("<root><shape id='1'/><picture/><shape id='3'/></root>") as { root: Record<string, unknown> };
  expect(Object.keys(result.root)).toEqual(["shape", "picture"]);
});

it("XMLだけを展開してメディアの展開を省き、内容の集計は全展開と一致する", () => {
  const data = generate({ slides: 2, media: "unique", table: true });
  const all = probe(data, "all-saxes");
  const selected = probe(data, "xml-saxes");
  const ordered = probe(data, "xml-ordered");
  expect(selected.inventory).toEqual(all.inventory);
  expect(ordered.inventory).toEqual(selected.inventory);
  expect(selected.inventory).toMatchObject({ slides: 2, shapes: 60, pictures: 2, cells: 100, runs: 280 });
  expect(selected.archive.selectedBytes).toBeLessThan(all.archive.selectedBytes);
  expect(Object.keys(extract(data, true).parts).some((path) => path.includes("/media/"))).toBe(false);
});

it("圧縮サイズ・宣言展開サイズ・部品サイズ・ファイル数を検査する", () => {
  const data = zipSync({ "a.xml": strToU8("<r/>"), "b.xml": strToU8("<r/>") });
  for (const change of [{ compressedBytes: 1 }, { expandedBytes: 1 }, { xmlPartBytes: 1 }, { files: 1 }]) {
    expect(() => extract(data, true, { ...LIMITS, ...change })).toThrow();
  }
  expect(() => extract(new Uint8Array([1, 2, 3]), true)).toThrow();
});

it("固定したmanifestの資料に改変があれば拒否し、内容の欠落も検出する", async () => {
  const fixtures = await manifest();
  expect(() => verifyBytes(fixtures[0]!, new Uint8Array([1]))).toThrow(/SHA-256/);
  const inventory = probe(generate({ slides: 1, media: "shared", table: false })).inventory!;
  expect(() => verifyInventory({ ...fixtures[0]!, expected: { slides: 2 } }, inventory)).toThrow(/slides/);
});

it("合成資料の生成を再現できる", () => {
  const config = { slides: 1, media: "shared", table: false } as const;
  expect(generate(config)).toEqual(generate(config));
});

it("p95は上側の順位を使い、標本不足や予算超過を合格にしない", () => {
  expect(distribution(Array.from({ length: 30 }, (_, i) => i + 1))).toEqual({ p50: 15, p95: 29, max: 30 });
  expect(() => distribution([])).toThrow();
  expect(() => assertBudget(3, 10, 5, 250, 100, 256)).toThrow(/30/);
  expect(() => assertBudget(30, 251, 5, 250, 100, 256)).toThrow(/読込時間/);
  expect(() => assertBudget(30, 10, 5, 250, 257, 256)).toThrow(/RSS/);
  expect(() => assertBudget(30, 10, 5, 250, 100, 256)).not.toThrow();
});

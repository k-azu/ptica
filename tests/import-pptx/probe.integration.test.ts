import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { manifest, verifyBytes, verifyInventory } from "./fixtures.ts";
import { generate } from "./generate.ts";
import { extract, LIMITS, sourceInventory } from "./probe.ts";
import { NS, parseSaxes as parse, textOf, walk } from "./xml.ts";

// Regenerates the synthetic import decks.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

describe("Source XML inventory", () => {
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
    for (const [xml, message] of [
      ["<r><x></r>", "unexpected close tag"],
      ["<q:r/>", "unbound namespace prefix"],
      ['<!DOCTYPE r [<!ENTITY x "abc">]><r>&x;</r>', "DTD・実体宣言は評価対象外です"],
      [`${"<r>".repeat(70)}${"</r>".repeat(70)}`, "XMLの深さが上限を超えています"],
      ["<r>&#0;</r>", "malformed character entity"],
    ] as const) {
      expect(() => parse(xml)).toThrow(message);
    }
  });
});

it("Counts source XML content without expanding media", async () => {
  const data = await generate({ slides: 2, media: "unique", table: true });
  expect(sourceInventory(data)).toMatchObject({ slides: 2, shapes: 60, pictures: 2, cells: 100, runs: 280 });
  expect(Object.keys(extract(data)).some((path) => path.includes("/media/"))).toBe(false);
});

it("圧縮サイズ・宣言展開サイズ・部品サイズ・ファイル数を検査する", () => {
  const data = zipSync({ "a.xml": strToU8("<r/>"), "b.xml": strToU8("<r/>") });
  for (const [change, message] of [
    [{ compressedBytes: 1 }, "圧縮サイズの上限を超えています"],
    [{ expandedBytes: 1 }, "ZIPの宣言サイズ・件数が上限を超えています"],
    [{ xmlPartBytes: 1 }, "XML部品のサイズが上限を超えています"],
    [{ files: 1 }, "ZIPの宣言サイズ・件数が上限を超えています"],
  ] as const) {
    expect(() => extract(data, { ...LIMITS, ...change })).toThrow(message);
  }
  expect(() => extract(new Uint8Array([1, 2, 3]))).toThrow("invalid zip data");
});

it("固定したmanifestの資料に改変があれば拒否し、内容の欠落も検出する", async () => {
  const fixtures = await manifest();
  expect(() => verifyBytes(fixtures[0]!, new Uint8Array([1]))).toThrow(/SHA-256/);
  const inventory = sourceInventory(await generate({ slides: 1, media: "shared", table: false }));
  expect(() => verifyInventory({ ...fixtures[0]!, expected: { slides: 2 } }, inventory)).toThrow(/slides/);
});

it("合成資料の生成を再現できる", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const config = { slides: 1, media: "shared", table: false } as const;
  expect(await generate(config)).toEqual(await generate(config));
});

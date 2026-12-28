import { readFileSync } from "node:fs";
import { bulletNumbers } from "@ptica/core/engine";
import { saveSlideTemplate } from "@ptica/document";
import { getTextBody } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import { XMLParser } from "fast-xml-parser";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { bulletDeck } from "../examples/bullet-deck.ts";
import { images } from "../examples/sample-deck.ts";

it.each(["l", "\uf06c"])("大きい黒丸%sはPowerPointの通常コードで出力し、元の文書は変更しない", async (char) => {
  const deck = bulletDeck();
  const body = getTextBody(deck, "t");
  const bullet = { kind: "char", char, font: { kind: "name", value: "Wingdings" }, size: 100000 } as const;
  body.paragraphs[5]!.bullet = bullet;
  const options = { resolveAsset: (a: { id: string }) => images[a.id]! };
  const xml = (await exportPptxParts(deck, options)).data.get("ppt/slides/slide1.xml") as string;
  expect(xml).toContain('<a:buFont typeface="Wingdings" panose="05000000000000000000" pitchFamily="2" charset="2"/><a:buChar char="l"/>');
  expect(body.paragraphs[5]!.bullet).toEqual(bullet);
  const bytes = (await exportPptx(deck, options)).data;
  expect((await exportPptx(deck, options)).data).toEqual(bytes);
  const copy = importPptx(bytes);
  expect(copy.diagnostics).toEqual([]);
  const text = getTextBody(copy.deck, copy.deck.slides[0]!.elements[0]!.id);
  expect(text.paragraphs[5]!.bullet).toEqual({ ...bullet, char: "l" });
  expect(loadDocument(officeSdk.saveDocument(copy.deck, copy.images)).deck).toEqual(copy.deck);
});

it("番号の振り直し・独立書式・画像・タブ位置をPPTXで往復できる", async () => {
  const deck = bulletDeck();
  const options = { resolveAsset: (a: { id: string }) => images[a.id]! };
  const parts = (await exportPptxParts(deck, options)).data;
  const xml = parts.get("ppt/slides/slide1.xml") as string;
  const nums = [...xml.matchAll(/<a:buAutoNum[^>]+/g)].map((m) => m[0]);
  expect(nums.map((n) => n.match(/startAt="(\d+)"/)?.[1])).toEqual(["3", "3", "1", undefined]);
  expect(xml).toContain('<a:buSzPts val="1200"/>');
  expect(xml).toContain("<a:buBlip><a:blip r:embed=");
  const bytes = (await exportPptx(deck, options)).data;
  expect((await exportPptx(deck, options)).data).toEqual(bytes);
  const copy = importPptx(bytes);
  expect(copy.diagnostics).toEqual([]);
  const box = copy.deck.slides[0]!.elements[0]!;
  const paragraphs = getTextBody(copy.deck, box.id).paragraphs;
  expect(bulletNumbers(paragraphs)).toEqual(["C.", "D.", "A.", "B.", undefined, undefined]);
  expect(paragraphs[0]!.bullet).toMatchObject({
    size: 80000,
    color: { kind: "rgb", value: "CC0000" },
    font: { kind: "name", value: "Arial" },
  });
  expect(paragraphs[2]!.bullet).toMatchObject({ restart: true, sizePoints: 1200 });
  expect(paragraphs[4]!.bullet).toMatchObject({ kind: "image", size: 75000 });
  expect(Object.values(copy.images)).toEqual([images.gradient]);
  for (const p of paragraphs)
    expect(p).toMatchObject({
      marginLeft: points(24),
      indent: -points(18),
      defaultTabSize: points(36),
      tabs: [{ position: points(180), align: "decimal" }],
      spaceBefore: { kind: "points", value: 300 },
      spaceAfter: { kind: "percent", value: 50000 },
    });
});
it("画像箇条書きだけのアセットも文書とスライドテンプレートに保存される", () => {
  const deck = bulletDeck();
  for (const bytes of [officeSdk.saveDocument(deck, images), saveSlideTemplate(officeSdk.storeDocument(deck), "s", images)]) {
    const copy = loadDocument(bytes);
    expect(copy.deck).toEqual(deck);
    expect(copy.images.gradient).toEqual(images.gradient);
  }
});

it("マスターに置いた画像箇条書きの関係先を、そのマスターから解決する", async () => {
  const deck = bulletDeck();
  const box = structuredClone(deck.slides[0]!.elements[0]!);
  box.id = "master-text";
  deck.masters = [{ id: "master", name: "原本", background: { kind: "none" }, elements: [box] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "レイアウト", background: { kind: "none" }, elements: [] }];
  deck.slides[0]!.masterLayoutId = "layout";
  const copy = importPptx((await exportPptx(deck, { resolveAsset: (a) => images[a.id]! })).data);
  expect(copy.diagnostics).toEqual([]);
  const master = copy.deck.masters?.find((m) =>
    m.elements.some((e) => e.type === "shape" && e.text?.paragraphs.some((p) => p.bullet.kind === "image")),
  );
  expect(master).toBeDefined();
  expect(Object.values(copy.images)).toEqual([images.gradient]);
});
it("GIFの画像箇条書きも画像実体と寸法を保持する", async () => {
  const deck = bulletDeck();
  const data = Uint8Array.from(Buffer.from("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7", "base64"));
  Object.assign(deck.assets[0]!, { mimeType: "image/gif", pixelWidth: 1, pixelHeight: 1 });
  const copy = importPptx((await exportPptx(deck, { resolveAsset: () => data })).data);
  expect(copy.diagnostics).toEqual([]);
  expect(copy.deck.assets[0]).toMatchObject({ mimeType: "image/gif", pixelWidth: 1, pixelHeight: 1 });
  expect(Object.values(copy.images)).toEqual([data]);
});

it("PowerPoint実ファイルの既定黒丸とフォント属性・文字コードが一致する", async () => {
  const reference = JSON.parse(readFileSync(new URL("./fixtures/powerpoint-bullets.json", import.meta.url), "utf8")) as {
    bullets: { font: Record<string, string>; char: string }[];
  };
  for (const expected of reference.bullets) {
    const deck = bulletDeck();
    getTextBody(deck, "t").paragraphs = [
      {
        ...getTextBody(deck, "t").paragraphs[0]!,
        bullet: { kind: "char", char: expected.char, font: { kind: "name", value: expected.font.typeface! }, size: 100000 },
      },
    ];
    const xml = (await exportPptxParts(deck, { resolveAsset: (a) => images[a.id]! })).data.get("ppt/slides/slide1.xml") as string;
    const font = xml.match(/<a:buFont\s[^>]*\/>/)![0];
    const parsed = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "" }).parse(font);
    expect(parsed["a:buFont"]).toEqual(expected.font);
    expect(xml).toContain(`<a:buChar char="${expected.char}"/>`);
  }
});

it("通常フォントのlや独自Unicode黒丸はPowerPointの記号コードへ変換しない", async () => {
  for (const [char, font] of [
    ["l", "Arial"],
    ["●", "Arial"],
    ["●", "Wingdings"],
    ["\uf06c", "Arial"],
  ]) {
    const deck = bulletDeck();
    getTextBody(deck, "t").paragraphs[5]!.bullet = { kind: "char", char: char!, font: { kind: "name", value: font! }, size: 100000 };
    const copy = importPptx((await exportPptx(deck, { resolveAsset: (a) => images[a.id]! })).data);
    expect(getTextBody(copy.deck, copy.deck.slides[0]!.elements[0]!.id).paragraphs[5]!.bullet).toEqual({
      kind: "char",
      char,
      font: { kind: "name", value: font },
      size: 100000,
    });
  }
});

const auto = (startAt?: number, type = "arabicPeriod") =>
  `<a:buAutoNum type="${type}"${startAt === undefined ? "" : ` startAt="${startAt}"`}/>`;
const none = "<a:buNone/>";

// The numbers that PowerPoint 16.0 draws for these paragraphs. A sequence continues while the scheme and startAt stay the same.
it.each<[string, [level: number, bullet: string][], (string | undefined)[]]>([
  [
    "the same start on each paragraph",
    [
      [0, auto(3)],
      [0, auto(3)],
      [0, auto(3)],
    ],
    ["3.", "4.", "5."],
  ],
  [
    "a missing start, which means 1",
    [
      [0, auto()],
      [0, auto(1)],
      [0, auto()],
      [0, auto(3)],
      [0, auto()],
    ],
    ["1.", "2.", "3.", "3.", "1."],
  ],
  [
    "another start",
    [
      [0, auto(3)],
      [0, auto(3)],
      [0, auto(1)],
      [0, auto(1)],
      [0, auto(3)],
    ],
    ["3.", "4.", "1.", "2.", "3."],
  ],
  [
    "consecutive starts",
    [
      [0, auto(3)],
      [0, auto(4)],
      [0, auto(5)],
      [0, auto(5)],
    ],
    ["3.", "4.", "5.", "6."],
  ],
  [
    "another scheme",
    [
      [0, auto(3)],
      [0, auto(3, "alphaUcPeriod")],
      [0, auto(3)],
      [0, auto(3)],
    ],
    ["3.", "C.", "3.", "4."],
  ],
  [
    "a paragraph without a number",
    [
      [0, auto(3)],
      [0, auto(3)],
      [0, none],
      [0, auto(3)],
      [0, auto(3)],
    ],
    ["3.", "4.", undefined, "3.", "4."],
  ],
  [
    "deeper paragraphs",
    [
      [0, auto(3)],
      [1, none],
      [0, auto(3)],
      [1, auto(5)],
      [1, auto(5)],
      [0, auto(3)],
      [1, auto(5)],
    ],
    ["3.", undefined, "4.", "5.", "6.", "5.", "5."],
  ],
  [
    "a format that is approximated",
    [
      [0, auto(3, "arabicPlain")],
      [0, auto(3, "arabicPlain")],
    ],
    ["3.", "4."],
  ],
])("reads and writes the numbers of PowerPoint for %s", async (_name, paragraphs, numbers) => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("t", createFrame(0, 0, points(300), points(200)), createTextBody([createParagraph([])]))]),
  );
  const files = unzipSync((await exportPptx(deck)).data);
  const part = "ppt/slides/slide1.xml";
  const xml = paragraphs.map(([level, bullet]) => `<a:p><a:pPr lvl="${level}">${bullet}</a:pPr><a:r><a:t>x</a:t></a:r></a:p>`).join("");
  files[part] = strToU8(strFromU8(files[part]!).replace(/<a:p>.*<\/a:p>/s, xml));
  const read = (bytes: Uint8Array) => {
    const copy = importPptx(bytes).deck;
    return { copy, numbers: bulletNumbers(getTextBody(copy, copy.slides[0]!.elements[0]!.id).paragraphs) };
  };
  const { copy, numbers: imported } = read(zipSync(files));
  expect(imported).toEqual(numbers);
  const { data, diagnostics } = await exportPptx(copy);
  expect(diagnostics).toEqual([]);
  expect(read(data).numbers).toEqual(numbers);
  const starts = (text: string) => [...text.matchAll(/<a:buAutoNum[^>]+/g)].map(([tag]) => tag.match(/startAt="(\d+)"/)?.[1] ?? "1");
  expect(starts(strFromU8(unzipSync(data)[part]!))).toEqual(starts(xml));
});

it("reports a restart that PowerPoint cannot show, because the start and the scheme stay the same", async () => {
  const deck = createEmptyDeck();
  const item = (restart?: boolean) =>
    createParagraph([createTextRun("x")], { bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1, ...(restart && { restart }) } });
  const body = createTextBody([item(true), item(), item(true), item(), createParagraph([createTextRun("x")]), item(true)]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, points(300), points(200)), body)]));
  const { diagnostics } = await exportPptx(deck);
  expect(diagnostics.map(({ code, path }) => [code, path?.slice(-2)])).toEqual([["numbering-restart-not-exported", ["paragraphs", 2]]]);
});

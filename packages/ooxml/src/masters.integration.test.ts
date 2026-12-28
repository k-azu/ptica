import { importMasters, masterGraphics } from "@ptica/core/engine";
import {
  addSlide,
  addStandardMaster,
  type Bullet,
  createDeck,
  createEmptyDeck,
  createSlide,
  createTextRun,
  Editor,
  masterPlaceholder,
  setDefaultMasterLayout,
  setPlainText,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/extension-office/model";
import { XMLParser } from "fast-xml-parser";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { masterDeck } from "../examples/master-deck.ts";

const bullets: Bullet[] = [
  { kind: "none" },
  { kind: "char", char: "•", size: 100000 },
  { kind: "number", scheme: "arabicPeriod", startAt: 3 },
];

it.each(bullets.flatMap((bullet) => [0, 2, 8].map((level) => ({ bullet, level }))))(
  "原本と同じ箇条書き設定も省略せず出力する: $bullet.kind / level $level",
  async ({ bullet, level }) => {
    const editor = new Editor(createDeck());
    const layout = editor.deck.masterLayouts![0]!;
    expect(
      editor.transact({
        operations: upsertMasterLayout(editor.deck, {
          ...layout,
          elements: layout.elements.map((el) =>
            el.type === "shape" && el.placeholder?.kind === "body" && el.text
              ? { ...el, text: { ...el.text, paragraphs: el.text.paragraphs.map((p) => ({ ...p, bullet, level })) } }
              : el,
          ),
        }),
      }).ok,
    ).toBe(true);
    expect(editor.transact({ operations: addSlide(editor.deck, "s") }).ok).toBe(true);
    const body = editor.deck.slides[0]!.elements.find((el) => el.placeholder?.kind === "body")!;
    expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: body.id }, "本文1\n本文2\n") }).ok).toBe(true);
    const result = await exportPptxParts(editor.deck);
    const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "" });
    const shapes = parser.parse(result.data.get("ppt/slides/slide1.xml") as string)["p:sld"]["p:cSld"]["p:spTree"]["p:sp"];
    const shape = shapes.find(
      (s: { "p:nvSpPr": { "p:nvPr": { "p:ph": { type: string } } } }) => s["p:nvSpPr"]["p:nvPr"]["p:ph"].type === "body",
    );
    const paragraphs = shape["p:txBody"]["a:p"];
    expect(paragraphs).toHaveLength(3);
    for (const [index, p] of paragraphs.entries()) {
      expect(p["a:pPr"], "PowerPointの本文既定値へ落ちないよう、空段落にも箇条書きの種類を明示する").toBeDefined();
      expect(Number(p["a:pPr"].lvl ?? 0)).toBe(level);
      const tag = bullet.kind === "none" ? "a:buNone" : bullet.kind === "char" ? "a:buChar" : "a:buAutoNum";
      expect(p["a:pPr"]).toHaveProperty(tag);
      if (bullet.kind === "char") expect(p["a:pPr"][tag].char).toBe(bullet.char);
      if (bullet.kind === "number")
        expect(p["a:pPr"][tag]).toEqual({ type: bullet.scheme, ...(index === 0 ? { startAt: String(bullet.startAt) } : {}) });
    }
    // 位置と文字書式の継承は維持する。
    expect(shape["p:spPr"]).not.toHaveProperty("a:xfrm");
    expect(paragraphs[0]["a:r"]["a:rPr"]).not.toHaveProperty("sz");
    const copy = importPptx((await exportPptx(editor.deck)).data).deck.slides[0]!.elements.find((el) => el.placeholder?.kind === "body");
    expect(copy?.type === "shape" && copy.text!.paragraphs.map((p) => ({ bullet: p.bullet, level: p.level }))).toEqual(
      Array.from({ length: 3 }, (_, i) => ({
        bullet:
          bullet.kind === "number" ? { ...bullet, startAt: i === 0 ? bullet.startAt : 1, ...(i === 0 ? { restart: true } : {}) } : bullet,
        level,
      })),
    );
  },
);

it("取り込んだマスターは独立した原本として保存し、適用したページからPPTXでも参照する", async () => {
  const source = masterDeck(),
    editor = new Editor(source);
  const result = importMasters(editor.deck, source, ["m"]);
  expect(editor.transact({ operations: result.operations }).ok).toBe(true);
  const layout = editor.deck.masterLayouts!.find((l) => l.masterId === result.masterIds[0])!;
  expect(editor.transact({ operations: addSlide(editor.deck, "imported-slide", undefined, layout.id) }).ok).toBe(true);
  const deck = editor.deck;
  const output = await exportPptx(deck);
  expect(output.diagnostics).toEqual([]);
  expect((await exportPptx(deck)).data).toEqual(output.data);
  const loaded = importPptx(output.data);
  expect(loaded.diagnostics).toEqual([]);
  expect(loaded.deck.masters!.filter((m) => m.name === "共通")).toHaveLength(2);
  expect(loaded.deck.masterLayouts).toHaveLength(4);
  const first = loaded.deck.masterLayouts!.find((l) => l.id === loaded.deck.slides[0]!.masterLayoutId)!;
  const last = loaded.deck.masterLayouts!.find((l) => l.id === loaded.deck.slides[2]!.masterLayoutId)!;
  expect(first.masterId).not.toBe(last.masterId);
  expect(masterGraphics(loaded.deck, loaded.deck.slides[2]!).map((e) => e.name)).toEqual(["Shape logo"]);
});

it("既定から追加したスライドはネイティブ原本へ接続し、出力できない追加時設定を診断する", async () => {
  const editor = new Editor(createEmptyDeck());
  editor.transact({ operations: addStandardMaster(editor.deck, "standard") });
  const id = editor.deck.masterLayouts![1]!.id;
  editor.transact({ operations: setDefaultMasterLayout(editor.deck, id) });
  editor.transact({ operations: addSlide(editor.deck, "new") });
  const result = await exportPptx(editor.deck);
  expect(result.diagnostics.map((d) => d.code)).toEqual(["default-layout-not-exported"]);
  const loaded = importPptx(result.data).deck;
  expect(loaded.masterLayouts!.find((layout) => layout.id === loaded.slides[0]!.masterLayoutId)?.name).toBe("左右比較");
  expect(loaded.slides[0]!.elements).toHaveLength(3);
  expect(loaded.defaultMasterLayoutId).toBeUndefined();
});

it("共通図形と空枠をネイティブマスター・レイアウトへ出力し、関係と未使用レイアウトを再読込できる", async () => {
  const deck = masterDeck();
  const result = await exportPptx(deck);
  expect(result.data).toEqual((await exportPptx(deck)).data);
  expect(result.diagnostics).toEqual([]);
  const parts = (await exportPptxParts(deck)).data;
  expect(parts.get("ppt/slideMasters/slideMaster1.xml")).toContain('name="共通"');
  expect(parts.get("ppt/slideLayouts/slideLayout1.xml")).toContain('type="pic"');
  expect(parts.get("ppt/slides/slide1.xml")).not.toContain('name="logo"');
  const copy = importPptx(result.data);
  const twice = importPptx((await exportPptx(copy.deck)).data);
  expect(twice.deck.masters).toHaveLength(deck.masters!.length);
  expect(twice.deck.masterLayouts).toHaveLength(deck.masterLayouts!.length);
  expect(copy.diagnostics).toEqual([]);
  expect(copy.deck.masterLayouts!.some((l) => l.name === "未使用のレイアウト")).toBe(true);
  expect(masterGraphics(copy.deck, copy.deck.slides[0]!).map((el) => el.name)).toEqual(["Shape logo"]);
  const title = copy.deck.slides[0]!.elements[0]!;
  expect(title).toMatchObject({
    placeholder: { kind: "title" },
    text: { paragraphs: [{ inlines: [{ text: "タイトル本文", style: { size: 3200 } }] }] },
  });
  expect(title.frame).toEqual(deck.slides[0]!.elements[0]!.frame);
  const editor = new Editor(copy.deck),
    master = copy.deck.masters!.find((m) => m.name === "共通")!;
  expect(
    editor.transact({
      operations: upsertSlideMaster(editor.deck, {
        ...master,
        elements: master.elements.map((el) => ({ ...el, frame: { ...el.frame, x: 900000 } })),
      }),
    }).ok,
  ).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]!.frame.x).toBe(900000);
});

it("レイアウトのない原本と、削除・移動した個別番号枠を往復保存する", async () => {
  const e = new Editor(masterDeck());
  const master = e.deck.masters![0]!;
  expect(
    e.transact({ operations: upsertSlideMaster(e.deck, { ...master, id: "unused-master", name: "未使用マスター", elements: [] }) }).ok,
  ).toBe(true);
  const slot = e.deck.slides[0]!.elements.find((el) => el.type === "shape" && el.pageNumber)!;
  expect(e.transact({ operations: [{ type: "deleteElement", elementId: slot.id }] }).ok).toBe(true);
  const copy = importPptx((await exportPptx(e.deck)).data);
  expect(copy.deck.masters!.some((m) => m.name === "未使用マスター")).toBe(true);
  expect(copy.deck.slides[0]!.elements.some((el) => el.type === "shape" && el.pageNumber)).toBe(false);
});

it("レイアウトで非表示にした親の装飾を再読込でも表示しない", async () => {
  const deck = structuredClone(masterDeck());
  deck.masterLayouts![0]!.hideMasterGraphics = true;
  expect(masterGraphics(deck, deck.slides[0]!)).toEqual([]);
  const loaded = importPptx((await exportPptx(deck)).data);
  expect(masterGraphics(loaded.deck, loaded.deck.slides[0]!)).toEqual([]);
  expect(loaded.deck.slides[0]!.elements.length).toBe(deck.slides[0]!.elements.length);
});

it("マスターごとにテーマを出力し、配色・フォントの参照を往復しても保持する", async () => {
  const { createMasterLayout, applyMasterLayout, slideTheme } = await import("@ptica/extension-office/model");
  const editor = new Editor(masterDeck());
  const original = editor.deck.theme;
  for (const [index, master] of editor.deck.masters!.entries()) {
    const theme = {
      ...original,
      name: `テーマ${index}`,
      colors: { ...original.colors, accent1: index === 0 ? "FF0000" : "0000FF" },
      fonts: { ...original.fonts, minor: { latin: index === 0 ? "Arial" : "Calibri", eastAsian: index === 0 ? "メイリオ" : "Meiryo UI" } },
    };
    expect(editor.transact({ operations: upsertSlideMaster(editor.deck, { ...master, theme }) }).ok).toBe(true);
  }
  expect(editor.transact({ operations: createMasterLayout(editor.deck, "empty", "second-layout", "別テーマのレイアウト") }).ok).toBe(true);
  expect(editor.transact({ operations: applyMasterLayout(editor.deck, "s2", "second-layout") }).ok).toBe(true);
  const deck = editor.deck,
    parts = (await exportPptxParts(deck)).data;
  expect(parts.get("ppt/slideMasters/_rels/slideMaster1.xml.rels")).toContain("theme2.xml");
  expect(parts.get("ppt/slideMasters/_rels/slideMaster2.xml.rels")).toContain("theme3.xml");
  expect((await exportPptx(deck)).data).toEqual((await exportPptx(deck)).data);
  let imported = importPptx((await exportPptx(deck)).data);
  for (let i = 0; i < 2; i++) {
    expect(imported.diagnostics).toEqual([]);
    expect(imported.deck.theme).toEqual(original);
    expect(slideTheme(imported.deck, imported.deck.slides[0]!)).toEqual(deck.masters![0]!.theme);
    expect(slideTheme(imported.deck, imported.deck.slides[1]!)).toEqual(deck.masters![1]!.theme);
    const title = imported.deck.slides[0]!.elements.find((el) => el.placeholder?.kind === "title");
    expect(title?.type === "shape" && title.text!.paragraphs[0]!.endStyle.fonts.latin.kind).toBe("theme");
    imported = importPptx((await exportPptx(imported.deck)).data);
  }
});

it("keeps the prompts that a person wrote, and leaves out those of the program that made the file", async () => {
  const editor = new Editor(createDeck());
  const layout = editor.deck.masterLayouts![0]!;
  const id = (kind: string) => layout.elements.find((el) => el.placeholder?.kind === kind)!.id;
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: id("title") }, "What we decided") }).ok).toBe(true);
  expect(editor.transact({ operations: addSlide(editor.deck, "s", 0, layout.id) }).ok).toBe(true);
  const parts = (await exportPptxParts(editor.deck)).data;
  const path = "ppt/slideLayouts/slideLayout1.xml";
  const xml = parts.get(path) as string;
  expect(xml.match(/<p:ph[^>]*>/g)).toEqual([
    expect.stringMatching(/type="title".* hasCustomPrompt="1"/),
    expect.not.stringContaining("hasCustomPrompt"),
  ]);
  expect(parts.get("ppt/slides/slide1.xml")).not.toContain("hasCustomPrompt");
  const read = (from: string) => {
    parts.set(path, from);
    const data = zipSync(Object.fromEntries([...parts].map(([name, part]) => [name, typeof part === "string" ? strToU8(part) : part])));
    const [title] = importPptx(data).deck.masterLayouts![0]!.elements;
    return title?.type === "shape" && title.text!.paragraphs.map(({ inlines }) => inlines.map((run) => run.type === "text" && run.text));
  };
  expect(read(xml)).toEqual([["What we decided"]]);
  expect(read(xml.replace(' hasCustomPrompt="1"', ""))).toEqual([[]]);
});

it("親のタイトル・本文9階層をPPTXへ保存し、比較レイアウトの入力枠を重複なく再読込する", async () => {
  const e = new Editor(createDeck());
  const master = structuredClone(e.deck.masters![0]!);
  for (const el of master.elements)
    if (el.type === "shape" && el.text) {
      if (el.placeholder?.kind === "title") el.text.paragraphs[0]!.endStyle.size = 4100;
      if (el.placeholder?.kind === "body") el.text.paragraphs[3]!.endStyle.size = 1700;
    }
  expect(e.transact({ operations: upsertSlideMaster(e.deck, master) }).ok).toBe(true);
  expect(e.transact({ operations: addSlide(e.deck, "s", 0, e.deck.masterLayouts![1]!.id) }).ok).toBe(true);
  const parts = (await exportPptxParts(e.deck)).data;
  const xml = parts.get("ppt/slideMasters/slideMaster1.xml") as string;
  expect(xml).toContain("<p:txStyles>");
  expect(xml).toMatch(/<p:titleStyle>[\s\S]*?sz="4100"/);
  expect(xml).toMatch(/<p:bodyStyle>[\s\S]*?<a:lvl4pPr[\s\S]*?sz="1700"/);
  expect(xml).toContain("<a:lvl9pPr");
  const layout = parts.get("ppt/slideLayouts/slideLayout2.xml") as string;
  const ids = [...layout.matchAll(/<p:ph[^>]*idx="(\d+)"/g)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(ids.length);
  expect(layout).not.toContain('sz="4100"');
  expect(importPptx((await exportPptx(e.deck)).data).deck.slides[0]!.elements).toHaveLength(3);
  parts.set("ppt/slideMasters/slideMaster1.xml", xml.replaceAll('sz="4100"', 'sz="4700"'));
  const nativeEdit = zipSync(Object.fromEntries([...parts].map(([path, data]) => [path, typeof data === "string" ? strToU8(data) : data])));
  const changed = importPptx(nativeEdit).deck.slides[0]!.elements.find((el) => el.placeholder?.kind === "title")!;
  expect(changed).toMatchObject({ text: { paragraphs: [expect.objectContaining({ endStyle: expect.objectContaining({ size: 4700 }) })] } });
});

it.each([0, 1, 2, 4].flatMap((count) => [false, true].map((fallback) => ({ count, fallback }))))(
  "独自マスター $count / 既定マスター $fallback : マスターと全レイアウトの数値IDが重複しない",
  async ({ count, fallback }) => {
    const deck = createEmptyDeck();
    deck.masters = Array.from({ length: count }, (_, i) => ({
      id: `master-${i}`,
      name: `原本${i}`,
      background: { kind: "none" },
      elements: [],
    }));
    // 所属順と配列順が違い、最後のマスターにレイアウトがない場合も採番を共有する。
    deck.masterLayouts = [0, 1].flatMap((n) =>
      deck
        .masters!.filter((_, i) => count === 1 || i < count - 1)
        .map((master) => ({
          id: `${master.id}-layout-${n}`,
          masterId: master.id,
          name: `レイアウト${n}`,
          background: { kind: "none" as const },
          elements: [],
        })),
    );
    deck.slides = deck.masterLayouts.map((layout, i) => ({
      id: `slide-${i}`,
      masterLayoutId: layout.id,
      background: { kind: "none" },
      elements: [],
      notes: "",
    }));
    if (fallback || count === 0) deck.slides.push({ id: "plain", background: { kind: "none" }, elements: [], notes: "" });
    const parts = (await exportPptxParts(deck)).data;
    const ids = [...parts].flatMap(([path, xml]) =>
      typeof xml === "string" && (path === "ppt/presentation.xml" || /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(path))
        ? [...xml.matchAll(/<p:sld(?:Master|Layout)Id id="(\d+)"/g)].map((match) => Number(match[1]))
        : [],
    );
    const masterCount = count + (fallback || count === 0 ? 1 : 0);
    const layoutCount = deck.masterLayouts.length + (fallback || count === 0 ? 1 : 0);
    expect(ids).toHaveLength(masterCount + layoutCount);
    expect(new Set(ids).size, `重複を含むID: ${ids.join(", ")}`).toBe(ids.length);
    expect(ids.every((id) => id >= 2147483648 && id < 4294967296)).toBe(true);
    expect((await exportPptx(deck)).data).toEqual((await exportPptx(deck)).data);
  },
);

it.each([
  [true, true, undefined],
  [true, undefined, undefined],
  [true, false, false],
  [false, true, false],
  [undefined, undefined, true],
] as const)("欧文単語内改行の解決済み値をPPTX往復で保持する（%s / %s / %s）", async (masterValue, layoutValue, slideValue) => {
  const deck = createEmptyDeck();
  const master = masterPlaceholder("master-body", "body");
  const layout = structuredClone(master);
  layout.id = "layout-body";
  layout.placeholder!.sourceId = master.id;
  const body = structuredClone(layout);
  body.id = "body";
  body.placeholder!.sourceId = layout.id;
  for (const [element, value] of [
    [master, masterValue],
    [layout, layoutValue],
    [body, slideValue],
  ] as const) {
    const paragraph = element.text!.paragraphs[0]!;
    if (value !== undefined) paragraph.latinLineBreak = value;
    paragraph.inlines = [createTextRun("EnglishWordWrapping")];
  }
  deck.masters = [{ id: "master", name: "原本", background: { kind: "none" }, elements: [master] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "レイアウト", background: { kind: "none" }, elements: [layout] }];
  deck.slides = [{ ...createSlide("slide", [body]), masterLayoutId: "layout" }];
  const imported = importPptx((await exportPptx(deck)).data).deck;
  const copied = imported.slides[0]!.elements.find((el) => el.placeholder?.kind === "body")!;
  expect(copied.type === "shape" && !!copied.text!.paragraphs[0]!.latinLineBreak).toBe(!!slideValue);
  const copiedLayout = imported.masterLayouts!.find((l) => l.id === imported.slides[0]!.masterLayoutId)!;
  const placeholder = copiedLayout.elements.find((el) => el.placeholder?.kind === "body")!;
  expect(placeholder.type === "shape" && !!placeholder.text!.paragraphs[0]!.latinLineBreak).toBe(!!layoutValue);
});

it.each([
  ["middle", "middle", undefined],
  ["middle", undefined, undefined],
  ["middle", "top", "top"],
  [undefined, "middle", "bottom"],
  [undefined, undefined, "middle"],
] as const)(
  "keeps the resolved vertical alignment of the text in a line through PPTX (%s / %s / %s)",
  async (masterValue, layoutValue, slideValue) => {
    const deck = createEmptyDeck();
    const master = masterPlaceholder("master-body", "body");
    const layout = structuredClone(master);
    layout.id = "layout-body";
    layout.placeholder!.sourceId = master.id;
    const body = structuredClone(layout);
    body.id = "body";
    body.placeholder!.sourceId = layout.id;
    for (const [element, value] of [
      [master, masterValue],
      [layout, layoutValue],
      [body, slideValue],
    ] as const) {
      const paragraph = element.text!.paragraphs[0]!;
      if (value !== undefined) paragraph.fontAlign = value;
      paragraph.inlines = [createTextRun("EnglishWordWrapping")];
    }
    deck.masters = [{ id: "master", name: "Master", background: { kind: "none" }, elements: [master] }];
    deck.masterLayouts = [{ id: "layout", masterId: "master", name: "Layout", background: { kind: "none" }, elements: [layout] }];
    deck.slides = [{ ...createSlide("slide", [body]), masterLayoutId: "layout" }];
    const imported = importPptx((await exportPptx(deck)).data).deck;
    const copied = imported.slides[0]!.elements.find((el) => el.placeholder?.kind === "body")!;
    expect(copied.type === "shape" && copied.text!.paragraphs[0]!.fontAlign).toBe(slideValue);
    const copiedLayout = imported.masterLayouts!.find((l) => l.id === imported.slides[0]!.masterLayoutId)!;
    const placeholder = copiedLayout.elements.find((el) => el.placeholder?.kind === "body")!;
    expect(placeholder.type === "shape" && placeholder.text!.paragraphs[0]!.fontAlign).toBe(layoutValue);
  },
);

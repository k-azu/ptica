import {
  applyFormat,
  copyFormat,
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  findText,
  getTextBody,
  type Operation,
  replaceMatches,
  type ShapeElement,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";

const frame = createFrame(0, 0, 3000000, 1000000);
const box = (id: string, ...paragraphs: Parameters<typeof createTextRun>[0][]) =>
  createTextBox(id, frame, createTextBody(paragraphs.map((text) => createParagraph([createTextRun(text)]))));

function sample(): Deck {
  const deck = createEmptyDeck();
  const table = createTable("t", frame, 1, 2);
  table.cells[1]!.text = createTextBody([createParagraph([createTextRun("売上 Sales")])]);
  deck.slides.push(
    { ...createSlide("a", [box("x", "売上は売上", "sales SALES"), table]), notes: "売上のメモ" },
    createSlide("b", [
      {
        type: "group",
        id: "g",
        name: "",
        role: "none",
        description: "",
        frame,
        children: [box("in-group", "売上")],
      },
    ]),
  );
  return deck;
}
const commit = (e: Editor, operations: Operation[]) => {
  const result = e.transact({ operations });
  if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
};
const plain = (deck: Deck, id: string, cellId?: string) =>
  getTextBody(deck, id, cellId)
    .paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))
    .join("|");

describe("検索", () => {
  it("本文・セル・グループ・ノートを文書順に探す", () => {
    const found = findText(sample(), "売上");
    expect(found.map((m) => [m.slideId, m.elementId ?? "notes", m.from])).toEqual([
      ["a", "x", 0],
      ["a", "x", 3],
      ["a", "t", 0],
      ["a", "notes", 0],
      ["b", "in-group", 0],
    ]);
    expect(found[2]).toMatchObject({ cellId: expect.any(String) });
  });

  it("段落をまたぐ位置を本文の位置で返し、大文字と小文字の区別を選べる", () => {
    const deck = sample();
    expect(findText(deck, "sales").map((m) => m.text)).toEqual(["sales", "SALES", "Sales"]);
    expect(findText(deck, "sales", { matchCase: true }).map((m) => m.from)).toEqual([6]);
  });

  it("単語の一致は欧文の途中を除き、和文に隣り合う語は一致させる", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [box("x", "cat concat 猫cat")]));
    expect(findText(deck, "cat", { wholeWord: true }).map((m) => m.from)).toEqual([0, 12]);
  });

  it("空の検索語は一致なし、ページ番号と自動の日付は対象外", () => {
    const deck = sample();
    expect(findText(deck, "")).toEqual([]);
    const number = box("n", "1");
    number.pageNumber = { visible: true };
    deck.slides[0]!.elements.push(number);
    expect(findText(deck, "1")).toEqual([]);
  });
});

describe("置換", () => {
  it("すべて置換を1回のUndoで戻せる", () => {
    const e = new Editor(sample());
    const before = e.deck;
    commit(e, replaceMatches(e.deck, findText(e.deck, "売上"), "収益額"));
    expect(plain(e.deck, "x")).toBe("収益額は収益額|sales SALES");
    expect(e.deck.slides[0]!.notes).toBe("収益額のメモ");
    expect(plain(e.deck, "in-group")).toBe("収益額");
    expect(findText(e.deck, "売上")).toEqual([]);
    e.undo();
    expect(e.deck).toEqual(before);
  });

  it("一致の先頭の文字の書式を引き継ぎ、前の文字の書式に変わらない", () => {
    const deck = createEmptyDeck();
    const body = createTextBody([createParagraph([createTextRun("前"), createTextRun("太字", { bold: true }), createTextRun("後")])]);
    deck.slides.push(createSlide("s", [createTextBox("x", frame, body)]));
    const e = new Editor(deck);
    commit(e, replaceMatches(e.deck, findText(e.deck, "太字"), "強調"));
    const inlines = getTextBody(e.deck, "x").paragraphs[0]!.inlines;
    expect(inlines.map((i) => (i.type === "text" ? [i.text, i.style.bold] : []))).toEqual([
      ["前", false],
      ["強調", true],
      ["後", false],
    ]);
  });

  it("空の置換は削除で、改行は拒否する", () => {
    const e = new Editor(sample());
    commit(e, replaceMatches(e.deck, findText(e.deck, "売上"), ""));
    expect(plain(e.deck, "x")).toBe("は|sales SALES");
    expect(() => replaceMatches(e.deck, [], "a\nb")).toThrow("Replacement text must fit on one line.");
  });
});

describe("書式のコピー", () => {
  const styled = (): ShapeElement => {
    const shape = createShape("from", "ellipse", frame, {
      fill: { kind: "solid", color: { kind: "rgb", value: "112233" } },
      shadow: { color: { kind: "rgb", value: "000000" }, blurRadius: 1, distance: 1, angle: 0, rotateWithShape: true },
      text: createTextBody([createParagraph([createTextRun("元", { bold: true, size: 2400 })], { align: "center" })]),
    });
    return shape;
  };

  it("図形の塗り・線・影と文字の書式を写し、文字の内容と形は変えない", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [styled(), box("to", "先")]));
    const e = new Editor(deck);
    const before = e.deck;
    commit(e, applyFormat(e.deck, { elementId: "to" }, copyFormat(e.deck, { elementId: "from" })));
    const to = e.deck.slides[0]!.elements[1] as ShapeElement;
    expect(to.fill).toEqual({ kind: "solid", color: { kind: "rgb", value: "112233" } });
    expect(to.shadow).toBeDefined();
    expect(to.geometry).toBe("rect");
    const p = to.text!.paragraphs[0]!;
    expect(p.align).toBe("center");
    expect(p.inlines[0]).toMatchObject({ text: "先", style: { bold: true, size: 2400 } });
    e.undo();
    expect(e.deck).toEqual(before);
  });

  it("リンクは写さない", () => {
    const deck = createEmptyDeck();
    const from = createTextBox(
      "from",
      frame,
      createTextBody([createParagraph([createTextRun("元", { link: { url: "https://example.com" } })])]),
    );
    deck.slides.push(createSlide("s", [from, box("to", "先")]));
    const e = new Editor(deck);
    commit(e, applyFormat(e.deck, { elementId: "to" }, copyFormat(e.deck, { elementId: "from" })));
    expect(getTextBody(e.deck, "to").paragraphs[0]!.inlines[0]).not.toHaveProperty("style.link");
  });

  it("範囲には文字の書式だけを写す", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [styled(), box("to", "あいう")]));
    const e = new Editor(deck);
    commit(e, applyFormat(e.deck, { elementId: "to", from: 1, to: 2 }, copyFormat(e.deck, { elementId: "from" })));
    const p = getTextBody(e.deck, "to").paragraphs[0]!;
    expect(p.align).toBe("left");
    expect(p.inlines.map((i) => (i.type === "text" ? [i.text, i.style.bold] : []))).toEqual([
      ["あ", false],
      ["い", true],
      ["う", false],
    ]);
    expect((e.deck.slides[0]!.elements[1] as ShapeElement).fill.kind).toBe("none");
  });

  it("画像には線と影、グループには子へ、セルには塗りと文字を写す", () => {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    const table = createTable("t", frame, 1, 2);
    deck.slides.push(
      createSlide("s", [
        styled(),
        createImage("i", "p", frame),
        table,
        { type: "group", id: "g", name: "", role: "none", description: "", frame, children: [box("child", "子")] },
      ]),
    );
    const e = new Editor(deck);
    const format = copyFormat(e.deck, { elementId: "from" });
    commit(e, [
      ...applyFormat(e.deck, { elementId: "i" }, format),
      ...applyFormat(e.deck, { elementId: "g" }, format),
      ...applyFormat(e.deck, { elementId: "t", cellId: table.cells[1]!.id }, format),
    ]);
    const [, image, cells, group] = e.deck.slides[0]!.elements;
    expect(image?.type === "image" && image.shadow).toBeTruthy();
    expect(group?.type === "group" && group.children[0]?.type === "shape" && group.children[0].fill.kind).toBe("solid");
    expect(cells?.type === "table" && cells.cells[1]!.fill).toEqual(format.fill);
    expect(cells?.type === "table" && cells.cells[0]!.fill).not.toEqual(format.fill);
  });

  it("copies the opacity of a picture to pictures only, and an opaque picture makes them opaque", () => {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    const pictures = [createImage("faint", "p", frame, { alpha: 40000 }), createImage("opaque", "p", frame)];
    deck.slides.push(createSlide("s", [...pictures, styled()]));
    const e = new Editor(deck);
    const paste = (from: string, to: string) => commit(e, applyFormat(e.deck, { elementId: to }, copyFormat(e.deck, { elementId: from })));
    const alphas = () => e.deck.slides[0]!.elements.map((element) => "alpha" in element && element.alpha);
    paste("faint", "opaque");
    paste("faint", "from");
    expect(alphas()).toEqual([40000, 40000, false]);
    e.undo();
    e.undo();
    paste("opaque", "faint");
    expect(alphas()).toEqual([false, false, false]);
  });

  it("goes on several elements and on several cells of one table in one change", () => {
    const deck = createEmptyDeck();
    const table = createTable("t", frame, 1, 3);
    deck.slides.push(createSlide("s", [styled(), box("a", "一"), box("b", "二"), table]));
    const e = new Editor(deck);
    const format = copyFormat(e.deck, { elementId: "from" });
    const [first, , third] = table.cells;
    const targets = [{ elementId: "a" }, { elementId: "b" }, { elementId: "t", cellId: first!.id }, { elementId: "t", cellId: third!.id }];
    commit(e, applyFormat(e.deck, targets, format));
    const [, a, b, cells] = e.deck.slides[0]!.elements;
    for (const shape of [a, b]) expect(shape).toMatchObject({ fill: format.fill, text: { paragraphs: [{ align: "center" }] } });
    if (cells?.type !== "table") throw new Error("not a table");
    expect(cells.cells.map(({ fill }) => fill)).toEqual([format.fill, table.cells[1]!.fill, format.fill]);
    expect(cells.cells.map(({ text }) => text.paragraphs[0]!.align)).toEqual(["center", "left", "center"]);
  });

  it("書式を持たない要素はコピーできない", async () => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        {
          type: "custom",
          extension: "test.graph",
          id: "c",
          frame,
          role: "none",
          name: "",
          description: "",
          data: {},
          dataVersion: 1,
          references: { elements: {}, assets: {} },
        },
      ]),
    );
    expect(() => copyFormat(deck, { elementId: "c" })).toThrow(expect.objectContaining({ code: "invalid-target" }));
  });
});

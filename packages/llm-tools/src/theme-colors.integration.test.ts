import { resolveColor, themePalette } from "@ptica/core/engine";
import {
  createDeck,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

const measure = (_deck: unknown, body: { paragraphs: unknown[] }, width: number) => ({ width, height: body.paragraphs.length * 300000 });

it("グラデーションをpt表示で塗りなしと誤表示せず正本の値を返す", () => {
  const deck = createEmptyDeck();
  const shape = createTextBox("t", createFrame(0, 0, 1000000, 1000000), createTextBody([]));
  shape.fill = {
    kind: "gradient",
    angle: 2700000,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1" } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF", alpha: 50000 } },
    ],
  };
  deck.slides.push(createSlide("s", [shape]));
  const tools = createDeckTools(new Editor(deck));
  const result = toolValue(tools.execute("read_deck", { includePt: true }));
  expect(result.pt.slides[0].elements[0].gradient).toEqual(shape.fill);
  expect(result.pt.slides[0].elements[0]).not.toHaveProperty("fill");
});

it("read_deckは使われているテーマの配色・フォントと各スライドのテーマを返し、includePaletteで濃淡の一覧を付ける", () => {
  const deck = createDeck();
  const master = deck.masters![0]!;
  // 独自のテーマを持つマスターと、文書の既定のテーマを使うスライドを混ぜる。
  master.theme = { ...deck.theme, name: "ブランド", colors: { ...deck.theme.colors, accent1: "112233" } };
  deck.slides.push({ ...createSlide("brand"), masterLayoutId: deck.masterLayouts![0]!.id }, createSlide("plain"));
  const tools = createDeckTools(new Editor(deck));
  const view = toolValue(tools.execute("read_deck", {}));
  expect(view.themes.map((t: { id: string; colors: { accent1: string } }) => [t.id, t.colors.accent1])).toEqual([
    ["document", deck.theme.colors.accent1],
    [master.id, "112233"],
  ]);
  expect(view.themes[0].palette).toBeUndefined();
  expect(view.slides.map((s: { id: string; theme: string }) => [s.id, s.theme])).toEqual([
    ["brand", master.id],
    ["plain", "document"],
  ]);
  const palette = toolValue(tools.execute("read_deck", { includePalette: true })).themes[1].palette;
  const accent = palette.find((p: { name: string }) => p.name === "accent1");
  expect(accent.rgb).toBe("112233");
  expect(accent.variants.map((v: { tone: string }) => v.tone)).toEqual(["明るく80%", "明るく60%", "明るく40%", "暗く25%", "暗く50%"]);
  // 濃淡の色は、編集画面の色選択と同じ参照・同じRGB。
  expect(accent.variants[3]).toEqual({
    tone: "暗く25%",
    color: { kind: "theme", value: "accent1", transforms: [{ kind: "lumMod", value: 75000 }] },
    rgb: resolveColor({ kind: "theme", value: "accent1", transforms: [{ kind: "lumMod", value: 75000 }] }, master.theme),
  });
  expect(themePalette(master.theme).find((p) => p.name === "hlink")!.variants).toEqual([]);
  // スライドの詳細には、そのスライドに効いているテーマを添える。
  expect(toolValue(tools.execute("read_deck", { includeModel: true, slideId: "brand" })).theme).toMatchObject({
    id: master.id,
    colors: { accent1: "112233" },
  });
});

it("updateContent・addContentはテーマ色の名前・濃淡付きの参照・テーマのフォントを受け付け、pt表示は参照とRGBを返す", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("t", createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun("本文")])]))]),
  );
  const editor = new Editor(deck);
  const tools = createDeckTools(editor, { measureText: measure });
  const shade = { kind: "theme", value: "accent2", transforms: [{ kind: "lumMod", value: 50000 }] };
  const result = tools.execute("edit_deck", {
    baseVersion: 0,
    title: "テーマで配色",
    edits: [
      { type: "updateContent", elementId: "t", color: "accent1", fill: shade, fontFamily: { kind: "theme", value: "major" } },
      {
        type: "addContent",
        slideId: "s",
        content: {
          type: "shape",
          id: "box",
          geometry: "rect",
          x: 0,
          y: 100,
          width: 100,
          height: 50,
          fill: "accent3",
          line: { color: "dk2", width: 1 },
        },
      },
    ],
  });
  expect(result.isError, result.content).toBe(false);
  const text = editor.deck.slides[0]!.elements[0] as ShapeElement;
  expect(text.text!.paragraphs[0]!.inlines[0]!.style.color).toEqual({ kind: "theme", value: "accent1" });
  expect(text.text!.paragraphs[0]!.inlines[0]!.style.fonts).toEqual({
    latin: { kind: "theme", value: "major" },
    eastAsian: { kind: "theme", value: "major" },
  });
  expect(text.fill).toEqual({ kind: "solid", color: shade });
  const box = editor.deck.slides[0]!.elements[1] as ShapeElement;
  expect(box.fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent3" } });
  expect(box.line.kind === "solid" && box.line.color).toEqual({ kind: "theme", value: "dk2" });

  const pt = toolValue(tools.execute("read_deck", { includeModel: true, slideId: "s", includePt: true })).pt.slides[0].elements;
  expect(pt[0]).toMatchObject({
    color: { kind: "theme", value: "accent1" },
    colorRgb: deck.theme.colors.accent1,
    fill: shade,
    fillRgb: resolveColor(shade as never, deck.theme),
    fontTheme: { kind: "theme", value: "major" },
  });
  expect(pt[1]).toMatchObject({
    fill: { kind: "theme", value: "accent3" },
    line: { color: { kind: "theme", value: "dk2" }, rgb: deck.theme.colors.dk2 },
  });
  // RGBの6桁は従来どおり固定色。
  const fixed = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "固定色",
    edits: [{ type: "updateContent", elementId: "t", color: "aa00cc" }],
  });
  expect(fixed.isError, fixed.content).toBe(false);
  expect((editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style.color).toEqual({
    kind: "rgb",
    value: "AA00CC",
  });
  // pt表示の色とフォントは、そのままupdateContentに渡せる。
  const again = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "コピー",
    edits: [
      {
        type: "updateContent",
        elementId: "t",
        color: pt[0].color,
        fontFamily: pt[0].fontTheme,
        fill: pt[1].fill,
        line: { color: pt[1].line.color },
      },
    ],
  });
  expect(again.isError, again.content).toBe(false);
  // 不明なテーマ色の名前は拒否する。
  const bad = tools.execute("edit_deck", {
    baseVersion: editor.version,
    title: "誤り",
    edits: [{ type: "updateContent", elementId: "t", color: "accent9" }],
  });
  expect(bad.isError).toBe(true);
});

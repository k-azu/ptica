import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { loadDocument, saveDocument } from "../../packages/extension-office/src/document.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextRun,
  Editor,
  slideTheme,
  validateDeck,
} from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { inheritanceCase } from "./inheritance-case.ts";

const bytes = inheritanceCase();
const result = importPptx(bytes);

it("通常図形の0×0と水平線の0高さは継承扱いにしない", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createShape("zero", "rect", createFrame(0, 0, 0, 0)), createShape("line", "line", createFrame(0, 0, 1000000, 0))]),
  );
  const imported = importPptx(exportPptx(deck).data).deck;
  expect(imported.slides[0]!.elements.map((el) => el.frame)).toEqual(deck.slides[0]!.elements.map((el) => el.frame));
});

it("完全なxfrmを持つ再確認用資料も、元の継承と同じ解決済み文書になる", () => {
  expect(importPptx(inheritanceCase(4, true)).deck).toEqual(result.deck);
  expect(inheritanceCase(4, true)).not.toEqual(bytes);
});

it.each([
  ['cx="0" cy="0"', 10972800, 2743200],
  ['cx="3000000" cy="1000000"', 3000000, 1000000],
  ['cx="0" cy="1000000"', 0, 1000000],
])("プレースホルダー寸法%sは0×0だけ親から補い、位置と回転は保持する", (extent, cx, cy) => {
  const parts = unzipSync(bytes);
  const path = "ppt/slideLayouts/slideLayout1.xml";
  parts[path] = strToU8(
    strFromU8(parts[path]!).replace(
      '<a:xfrm><a:off x="914400" y="1828800"/></a:xfrm>',
      `<a:xfrm rot="600000" flipH="1"><a:off x="914400" y="1828800"/><a:ext ${extent}/></a:xfrm>`,
    ),
  );
  const imported = importPptx(zipSync(parts)).deck;
  expect(imported.slides[0]!.elements[1]!.frame).toMatchObject({ x: 914400, y: 1828800, cx, cy, rot: 600000, flipH: true });
  expect(imported.slides[2]!.elements[1]!.frame).toMatchObject({ x: 1828800, y: 2286000, cx, cy });
});

it("複数マスターの位置・日本語テーマ・段落レベルをスライドごとに解決する", () => {
  expect(result.diagnostics).toEqual([]);
  expect(validateDeck(result.deck)).toEqual([]);
  for (const [i, slide] of result.deck.slides.entries()) {
    const direct = i === 2;
    const font = i % 2 === 0 ? "Yu Gothic" : "Meiryo";
    const color = i % 2 === 0 ? "156082" : "C0504D";
    expect(slideTheme(result.deck, slide).fonts.minor.eastAsian).toBe(font);
    expect(slideTheme(result.deck, slide).colors.accent1).toBe(color);
    expect(slide.elements).toHaveLength(3);
    expect(slide.elements[0]).toMatchObject({
      frame: { x: 457200, y: 274320, cx: 10972800, cy: 914400 },
      text: { paragraphs: [{ inlines: [{ text: `継承の確認 ${i + 1}`, style: { size: 3600 } }] }] },
    });
    expect(slide.elements[1]).toMatchObject({
      frame: { x: direct ? 1828800 : i % 2 === 0 ? 914400 : 1371600, y: direct ? 2286000 : 1828800, cx: 10972800, cy: 2743200 },
      text: {
        insets: { left: direct ? 0 : 182880, top: 91440 },
        paragraphs: [
          {
            level: 0,
            inlines: [
              {
                text: "日本語とLatin",
                style: {
                  size: direct ? 2800 : 2400,
                  bold: !direct,
                  italic: !direct,
                  color: { kind: "theme", value: "accent1" },
                  fonts: { eastAsian: { kind: "theme", value: "minor" } },
                },
              },
            ],
          },
          { level: 1, marginLeft: 365760, inlines: [{ text: "第2レベル", style: { size: 2000, bold: false, italic: false } }] },
        ],
      },
    });
    expect(slide.elements[2]).toMatchObject({
      frame: { x: 457200, y: 5943600 },
      text: { paragraphs: [{ inlines: [{ text: "本文とは別の書式", style: { size: 1200 } }] }] },
    });
  }
});

it("線端の部分指定は未指定のサイズを継承し、明示noFillは線を消す", () => {
  expect(result.deck.slides[1]!.elements[1]).toMatchObject({
    line: {
      kind: "solid",
      width: 19050,
      color: { kind: "theme", value: "accent1" },
      headEnd: { type: "arrow", width: "lg", length: "lg" },
    },
  });
  expect(result.deck.slides[2]!.elements[1]).toMatchObject({ line: { kind: "none" } });
});

it("継承を解決した文書を編集・Undo/Redo・保存し、再出力できる", () => {
  const editor = new Editor(result.deck);
  const original = editor.deck;
  const elementId = original.slides[1]!.elements[1]!.id;
  expect(
    editor.transact({
      operations: [{ type: "replaceText", elementId, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("編集")])] }],
    }).ok,
  ).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(original);
  expect(editor.redo()?.ok).toBe(true);
  const loaded = loadDocument(saveDocument(editor.deck, {}));
  expect(loaded.deck).toEqual(editor.deck);
  // Windowsで作った資料（メイリオ）なので、macOSでの置き換わりは診断しない。
  const exported = exportPptx(loaded.deck, { fonts: { targets: ["windows"] } });
  // 取り込んだ役割はプレースホルダーとして出力され、再度取り込んでも同じ役割になる。
  expect(exported.diagnostics.map((d) => d.code)).toEqual([]);
  const roles = (deck: typeof loaded.deck) => deck.slides.map((slide) => slide.elements.map((el) => el.role).filter((r) => r !== "none"));
  const reimported = importPptx(exported.data).deck;
  expect(reimported.slides).toHaveLength(4);
  expect(roles(reimported)).toEqual(roles(loaded.deck));
  expect(inheritanceCase()).toEqual(bytes);
});

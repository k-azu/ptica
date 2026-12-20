import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
import { assertRequiredFonts, fontEvidence, fontNames, fontUsage } from "./environment.ts";

describe("比較対象フォントの確認", () => {
  it("メイリオの日本語別名を許容し、Meiryo UIとは区別する", () => {
    const fonts = [{ requested: "Meiryo", family: "Meiryo,メイリオ", fileSha256: "hash" }];
    expect(() => assertRequiredFonts(fonts, ["Meiryo"])).not.toThrow();
    expect(() => assertRequiredFonts([{ ...fonts[0]!, requested: "Meiryo UI" }], ["Meiryo UI"])).toThrow("Meiryo UI");
  });
  it("代替フォント・未計測・対象の欠落を合格にしない", () => {
    expect(() => assertRequiredFonts([{ requested: "Meiryo", family: "Liberation Sans", fileSha256: "hash" }], ["Meiryo"])).toThrow(
      "比較に必要なフォントを確認できません",
    );
    expect(() => assertRequiredFonts([{ requested: "Meiryo", error: "未計測" }], ["Meiryo"])).toThrow(
      "比較に必要なフォントを確認できません",
    );
    expect(() => assertRequiredFonts([], ["Meiryo"])).toThrow("比較に必要なフォントを確認できません");
  });
});

it("未使用テーマ名と本文・行高・箇条書きの指定を区別する", () => {
  const deck = createEmptyDeck();
  deck.theme.fonts = { major: { latin: "Unused", eastAsian: "Unused" }, minor: { latin: "Latin", eastAsian: "CJK" } };
  const body = createTextBody([
    createParagraph([createTextRun("ABC日本語")], {
      bullet: { kind: "char", char: "・", font: { kind: "name", value: "Bullet" }, size: 100000 },
    }),
  ]);
  deck.slides = [createSlide("s", [createTextBox("b", createFrame(0, 0, 1000000, 1000000), body)])];
  const evidence = fontEvidence(deck, [
    { requested: "Unused", family: "Fallback", fileSha256: "h" },
    { requested: "Latin", family: "Latin", fileSha256: "h" },
    { requested: "CJK", family: "CJK", fileSha256: "h" },
    { requested: "Bullet", family: "Fallback", fileSha256: "h" },
  ]);
  expect(evidence[0]).toMatchObject({ active: false, available: false, usedBy: [] });
  expect(evidence[3]).toMatchObject({ active: true, available: false, usedBy: [{ elementId: "b", purpose: "bullet" }] });
  expect(fontUsage(deck)).toContainEqual({ family: "CJK", slideId: "s", elementId: "b", purpose: "glyph" });
  body.paragraphs[0]!.inlines[0] = createTextRun("ABC");
  expect(
    fontUsage(deck)
      .filter((u) => u.family === "CJK")
      .map((u) => u.purpose),
  ).toEqual(["metrics"]);
});

it("マスターテーマと共通図形を追い、非表示番号は除く", () => {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("ABC")])]);
  const hidden = createTextBox("hidden", createFrame(0, 0, 1000000, 1000000), text);
  hidden.pageNumber = { visible: false };
  deck.masters = [
    {
      id: "master",
      name: "共通",
      background: { kind: "none" },
      theme: {
        ...deck.theme,
        fonts: { major: { latin: "Major", eastAsian: "MajorEA" }, minor: { latin: "MasterLatin", eastAsian: "MasterEA" } },
      },
      elements: [createTextBox("common", createFrame(0, 0, 1000000, 1000000), text)],
    },
  ];
  deck.masterLayouts = [{ id: "layout", name: "配置", background: { kind: "none" }, masterId: "master", elements: [] }];
  deck.slides = [{ ...createSlide("s", [hidden]), masterLayoutId: "layout" }];
  expect(fontNames(deck)).toContain("MasterLatin");
  expect(fontUsage(deck).some((u) => u.elementId === "common" && u.family === "MasterLatin")).toBe(true);
  expect(fontUsage(deck).some((u) => u.elementId === "hidden")).toBe(false);
});

// Synthetic presentation for comparing text rendering.
// 1つのテキストボックスで1つの条件だけを変える。フォントは Web と PowerPoint の両方にあるものを使う。

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  inches,
  type Paragraph,
  type ShapeElement,
  type TextBody,
  type TextStyle,
} from "@ptica/extension-office/model";
import type { TextAnchor } from "./anchors.ts";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

// 既存の PowerPoint PDF で直接取得できる句読点末尾を、行全体とは別に監視する。
export const anchors: TextAnchor[] = [
  { slideId: "bullets", elementId: "bullets-b2", text: "で検証する。", edge: "end" },
  { slideId: "bullets", elementId: "bullets-b2", text: "基づく。", edge: "end" },
];

export const deck = createEmptyDeck();
deck.theme.fonts = referenceFonts;
export const images: Record<string, Uint8Array> = {};
/** 見出し・条件名を除いた検証対象。 */
export const caseIds: string[] = [];

const JA =
  "スライドの文章が、WebとPowerPointで同じ位置で折り返されるかを確かめるための文章です。句読点（、。）や括弧「」の扱いにも注意します。";
const EN = "The quick brown fox jumps over the lazy dog. Internationalization and localization are long words.";
const MIXED = "PowerPointの互換性（compatibility）を、2026年10月の時点で検証する。Version 0.4 の設計に基づく。";
const KINSOKU =
  "これは禁則処理の確認です。行頭に句点。読点、閉じ括弧」や）が来ないこと、行末に開き括弧「や（が残らないことを見ます。ー長音ーやっゃゅょの小書きも含む。";

const outline = {
  kind: "solid",
  color: { kind: "rgb", value: "BFBFBF" },
  width: 6350,
  dash: "solid",
  headEnd: none(),
  tailEnd: none(),
} as const;

function none() {
  return { type: "none", width: "med", length: "med" } as const;
}

function box(id: string, x: number, y: number, w: number, h: number, body: TextBody): ShapeElement {
  caseIds.push(id);
  return createTextBox(id, createFrame(inches(x), inches(y), inches(w), inches(h)), body, { line: outline });
}

function para(text: string, style: Partial<TextStyle> = {}, props: Partial<Paragraph> = {}): Paragraph {
  return createParagraph([createTextRun(text, style)], props);
}

function label(id: string, x: number, y: number, w: number, text: string): ShapeElement {
  return createTextBox(
    id,
    createFrame(inches(x), inches(y), inches(w), inches(0.3)),
    createTextBody([para(text, { size: 1000, color: { kind: "rgb", value: "7F7F7F" } })]),
  );
}

/** 横に並べた条件のテキストボックス。 */
function row(slideId: string, title: string, cases: { name: string; body: TextBody; width?: number; height?: number }[]) {
  const elements: ShapeElement[] = [
    createTextBox(
      `${slideId}-title`,
      createFrame(inches(0.4), inches(0.2), inches(12.5), inches(0.6)),
      createTextBody([para(title, { size: 2400, bold: true })]),
    ),
  ];
  let x = 0.4;
  cases.forEach((c, i) => {
    const w = c.width ?? 2.4;
    elements.push(label(`${slideId}-l${i}`, x, 0.9, w, c.name), box(`${slideId}-b${i}`, x, 1.2, w, c.height ?? 5.8, c.body));
    x += w + 0.1;
  });
  deck.slides.push(createSlide(slideId, elements));
}

row("line-spacing", "行間", [
  { name: "100%", body: createTextBody([para(JA, {}, { lineSpacing: { kind: "percent", value: 100000 } })]) },
  { name: "80%", body: createTextBody([para(JA, {}, { lineSpacing: { kind: "percent", value: 80000 } })]) },
  { name: "120%", body: createTextBody([para(JA, {}, { lineSpacing: { kind: "percent", value: 120000 } })]) },
  { name: "150%", body: createTextBody([para(JA, {}, { lineSpacing: { kind: "percent", value: 150000 } })]) },
  { name: "固定 30pt", body: createTextBody([para(JA, {}, { lineSpacing: { kind: "points", value: 3000 } })]) },
]);

row("font-size", "文字サイズ", [
  { name: "10.5pt", body: createTextBody([para(JA, { size: 1050 })]) },
  { name: "14pt", body: createTextBody([para(JA, { size: 1400 })]) },
  { name: "24pt", body: createTextBody([para(JA, { size: 2400 })]) },
  { name: "32pt", body: createTextBody([para(JA, { size: 3200 })]), width: 4.4 },
]);

row("kinsoku", "禁則・混在", [
  { name: "禁則 幅2.4in", body: createTextBody([para(KINSOKU)]) },
  { name: "禁則 幅1.9in", body: createTextBody([para(KINSOKU)]), width: 1.9 },
  { name: "混在", body: createTextBody([para(MIXED)]) },
  { name: "英文 Calibri", body: createTextBody([para(EN, { lang: "en-US" })]) },
  {
    name: "英文 Arial",
    body: createTextBody([
      para(EN, { lang: "en-US", fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "theme", value: "minor" } } }),
    ]),
    width: 2.9,
  },
]);

row("box", "余白・配置・段落", [
  { name: "余白0", body: createTextBody([para(JA)], { insets: { left: 0, top: 0, right: 0, bottom: 0 } }) },
  {
    name: "余白0.3in",
    body: createTextBody([para(JA)], { insets: { left: inches(0.3), top: inches(0.3), right: inches(0.3), bottom: inches(0.3) } }),
  },
  { name: "上下中央", body: createTextBody([para(MIXED)], { anchor: "middle" }) },
  { name: "下揃え", body: createTextBody([para(MIXED)], { anchor: "bottom" }) },
  {
    name: "段落前後 12pt",
    body: createTextBody([
      para("1段落目の文章です。", {}, { spaceAfter: { kind: "points", value: 1200 } }),
      para("2段落目の文章です。", {}, { spaceBefore: { kind: "points", value: 1200 } }),
      para("3段落目（前50%）。", {}, { spaceBefore: { kind: "percent", value: 50000 } }),
    ]),
  },
]);

const bullet = { kind: "char", char: "•", size: 100000 } as const;
row("bullets", "箇条書き・配置", [
  {
    name: "記号・レベル",
    body: createTextBody([
      para("レベル0の項目。折り返したときの2行目の位置を見ます。", {}, { bullet, marginLeft: inches(0.25), indent: -inches(0.25) }),
      para("レベル1の項目。折り返しの位置。", {}, { bullet, level: 1, marginLeft: inches(0.5), indent: -inches(0.25) }),
    ]),
    width: 3,
  },
  {
    name: "番号",
    body: createTextBody(
      ["一つ目の項目", "二つ目の項目。少し長めにして折り返す。", "三つ目"].map((t) =>
        para(t, {}, { bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 }, marginLeft: inches(0.3), indent: -inches(0.3) }),
      ),
    ),
    width: 3,
  },
  { name: "中央揃え", body: createTextBody([para(MIXED, {}, { align: "center" })]) },
  { name: "両端揃え", body: createTextBody([para(JA, {}, { align: "justify" })]) },
]);

// カーニング（文字の組み合わせによる詰め）を PowerPoint が行うかを、行の幅で比べる。折り返さない。
// マスターは kern="1200"（12pt 以上をカーニング）なので、しきい値の前後の大きさを並べる。
const KERNING = ["さしすせそ", "ドキュメント", "ヴァイオリン", "AVATAR Wo To"];
const kerning = (size: number) =>
  createTextBody(
    KERNING.map((t) => para(t, { size })),
    { wrap: false },
  );
row("kerning", "カーニング", [
  { name: "10.5pt", body: kerning(1050) },
  { name: "18pt", body: kerning(1800) },
  { name: "32pt", body: kerning(3200), width: 4.4 },
  {
    name: "英文 Calibri 18pt",
    body: createTextBody([para("AVATAR Wolf Today", { lang: "en-US" }), para("VAVAVA Type LT", { lang: "en-US" })], { wrap: false }),
  },
]);

export const DENSE_TEXT =
  "Every line is less than 1 px off, but large or dense strokes fill so much of the box that the shift changes more than 1% of its pixels.";
export const NUMBERED_LINE_BREAK = "In a numbered paragraph Ptica fits one more character on the first line than PowerPoint does.";

export const knownDifferences: KnownDifference[] = [
  { slideId: "font-size", elementId: "font-size-b1", kind: "pixels", atMost: 0.0112, reason: DENSE_TEXT },
  { slideId: "font-size", elementId: "font-size-b3", kind: "pixels", atMost: 0.0172, reason: DENSE_TEXT },
  { slideId: "bullets", elementId: "bullets-b1", kind: "drawing", atMost: 234, reason: NUMBERED_LINE_BREAK },
  { slideId: "bullets", elementId: "bullets-b1", kind: "line-breaks", atMost: 4, reason: NUMBERED_LINE_BREAK },
];

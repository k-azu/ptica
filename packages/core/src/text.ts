// テキストの位置と置き換え。
//
// 位置はテキスト全体を通した整数（UTF-16 のコード単位）で表す。
// 段落の区切りと段落内の改行（LineBreak）はそれぞれ1として数える。
//
//   "ab" | "c"  → 位置 0 a 1 b 2 ¶ 3 c 4

import { OperationError } from "@ptica/drawingml";
import type { Color, ColorTransform, Deck, FontRef, Inline, Paragraph, SlideElement, TextBody, TextStyle } from "./drawing-view.ts";
import { mapElements, mapElementTextBodies } from "./element-traits.ts";

/** A text offset or range that the text does not have. Its code is invalid-range. */
export class TextRangeError extends OperationError {
  constructor(message: string) {
    super("invalid-range", message);
    this.name = "TextRangeError";
  }
}

export function inlineLength(inline: Inline): number {
  return inline.type === "text" ? inline.text.length : 1;
}

export function paragraphLength(p: Paragraph): number {
  let n = 0;
  for (const i of p.inlines) n += inlineLength(i);
  return n;
}

export function textLength(body: TextBody): number {
  return body.paragraphs.reduce((n, p) => n + paragraphLength(p), 0) + body.paragraphs.length - 1;
}

/** 位置を「段落の番号」と「段落内の位置」に変換する。 */
export function resolvePosition(body: TextBody, pos: number): { index: number; offset: number } {
  if (!Number.isInteger(pos) || pos < 0) throw new TextRangeError(`Invalid text offset: ${pos}`);
  let start = 0;
  for (let index = 0; index < body.paragraphs.length; index++) {
    const len = paragraphLength(body.paragraphs[index]!);
    if (pos <= start + len) {
      const offset = pos - start;
      assertNotInsideSurrogate(body.paragraphs[index]!, offset);
      return { index, offset };
    }
    start += len + 1;
  }
  throw new TextRangeError(`Text offset exceeds the text length: ${pos}`);
}

function assertNotInsideSurrogate(p: Paragraph, offset: number): void {
  let start = 0;
  for (const inline of p.inlines) {
    const len = inlineLength(inline);
    if (inline.type === "text" && offset > start && offset < start + len) {
      const code = inline.text.charCodeAt(offset - start);
      if (code >= 0xdc00 && code <= 0xdfff) throw new TextRangeError("A text offset cannot split a surrogate pair.");
    }
    start += len;
  }
}

/** 段落内の [from, to) のインライン要素を、テキストを分割して取り出す。 */
function sliceInlines(inlines: Inline[], from: number, to: number): Inline[] {
  const out: Inline[] = [];
  let start = 0;
  for (const inline of inlines) {
    const len = inlineLength(inline);
    const end = start + len;
    if (end > from && start < to) {
      if (inline.type === "text") {
        const text = inline.text.slice(Math.max(0, from - start), Math.min(len, to - start));
        if (text) out.push({ ...inline, text });
      } else {
        out.push(inline);
      }
    }
    start = end;
  }
  return out;
}

/**
 * [from, to) の内容を段落の配列として取り出す。
 * 先頭の段落はインライン要素だけが意味を持つ（置き換え時に元の段落の書式が使われる）。
 * 2つ目以降の段落は書式も含めて意味を持つ。
 */
export function extractText(body: TextBody, from: number, to: number): Paragraph[] {
  const a = resolvePosition(body, from);
  const b = resolvePosition(body, to);
  if (from > to) throw new TextRangeError(`Reversed text range: ${from} > ${to}`);
  const pa = body.paragraphs[a.index]!;
  if (a.index === b.index) return [{ ...pa, inlines: sliceInlines(pa.inlines, a.offset, b.offset) }];
  const pb = body.paragraphs[b.index]!;
  return [
    { ...pa, inlines: sliceInlines(pa.inlines, a.offset, paragraphLength(pa)) },
    ...body.paragraphs.slice(a.index + 1, b.index),
    { ...pb, inlines: sliceInlines(pb.inlines, 0, b.offset) },
  ];
}

/** 段落の配列としての内容の長さ（段落の区切りを含む）。 */
export function fragmentLength(paragraphs: Paragraph[]): number {
  return paragraphs.reduce((n, p) => n + paragraphLength(p), 0) + paragraphs.length - 1;
}

/**
 * The position that pos becomes when the text in [from, to) is replaced by text of the given length.
 *
 * - A position before the range stays, and one after it moves by the change in length.
 * - At the point of an insertion (from === to), a position stays before the inserted text, or moves after it with
 *   assoc 1. A position at either end of a replaced range stays outside it.
 * - A position inside the range keeps its offset into it, up to the length of the new text. A removal moves it to the
 *   start of the range, and a replacement of the whole text keeps it where it was, as far as the new text reaches.
 */
export function mapTextPosition(pos: number, change: { from: number; to: number; length: number }, assoc: -1 | 1 = -1): number {
  const { from, to, length } = change;
  if (pos < from || (pos === from && (from < to || assoc < 0))) return pos;
  if (pos >= to) return pos + length - (to - from);
  return from + Math.min(pos - from, length);
}

/**
 * [from, to) を段落の配列で置き換える。
 *
 * - 1段落: 元の段落の書式のまま、範囲の前後をつないで内容を差し込む
 * - n段落: 先頭は元の段落の書式、2つ目以降はそれぞれの書式を使う。
 *   最後の段落の後ろに、範囲の後ろの内容が続く
 *
 * extractText で取り出した内容で置き換えると元に戻る（Undo に使う）。
 */
export function replaceText(body: TextBody, from: number, to: number, fragment: Paragraph[]): TextBody {
  if (fragment.length === 0) throw new TextRangeError("Replacement content requires at least one paragraph.");
  if (from > to) throw new TextRangeError(`Reversed text range: ${from} > ${to}`);
  const a = resolvePosition(body, from);
  const b = resolvePosition(body, to);
  const pa = body.paragraphs[a.index]!;
  const pb = body.paragraphs[b.index]!;
  const head = sliceInlines(pa.inlines, 0, a.offset);
  const tail = sliceInlines(pb.inlines, b.offset, paragraphLength(pb));

  let replaced: Paragraph[];
  if (fragment.length === 1) {
    replaced = [{ ...pa, inlines: [...head, ...fragment[0]!.inlines, ...tail] }];
  } else {
    const last = fragment.at(-1)!;
    replaced = [
      { ...pa, inlines: [...head, ...fragment[0]!.inlines] },
      ...fragment.slice(1, -1),
      { ...last, inlines: [...last.inlines, ...tail] },
    ];
  }
  return {
    ...body,
    paragraphs: [...body.paragraphs.slice(0, a.index), ...replaced.map(normalizeParagraph), ...body.paragraphs.slice(b.index + 1)],
  };
}

export type TextLink = NonNullable<TextStyle["link"]>;

/** Whether two links lead to the same place. Undefined is no link. */
export function sameLink(a: TextLink | undefined, b: TextLink | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return "url" in a ? "url" in b && a.url === b.url : "slideId" in b && a.slideId === b.slideId;
}

export type TextStylePatch = Partial<Omit<TextStyle, "link" | "fonts">> & {
  fonts?: Partial<TextStyle["fonts"]>;
  link?: TextLink | null;
};

/** [from, to) の文字の書式を変える。段落の書式（段落末の書式を含む）は変えない。 */
export function formatText(body: TextBody, from: number, to: number, patch: TextStylePatch): TextBody {
  const fragment = extractText(body, from, to).map((p) => ({
    ...p,
    inlines: p.inlines.map((i) => ({ ...i, style: applyStylePatch(i.style, patch) })),
  }));
  // 書式は先頭以外の段落の書式も含めて fragment から取られるが、extractText は元の書式を持つので変わらない。
  return replaceText(body, from, to, fragment);
}

export function applyStylePatch(style: TextStyle, patch: TextStylePatch): TextStyle {
  const { link, fonts, ...rest } = patch;
  const out: TextStyle = { ...style, ...rest, fonts: { ...style.fonts, ...fonts } };
  if (link === null) delete out.link;
  else if (link !== undefined) out.link = link;
  return out;
}

/** 隣り合う同じ書式のテキストを1つにまとめ、空のテキストを除く。 */
export function normalizeParagraph(p: Paragraph): Paragraph {
  const inlines: Inline[] = [];
  for (const inline of p.inlines) {
    if (inline.type === "text" && inline.text === "") continue;
    const prev = inlines.at(-1);
    if (prev?.type === "text" && inline.type === "text" && sameStyle(prev.style, inline.style)) {
      inlines[inlines.length - 1] = { ...prev, text: prev.text + inline.text };
    } else {
      inlines.push(inline);
    }
  }
  return inlines.length === p.inlines.length && inlines.every((x, i) => x === p.inlines[i]) ? p : { ...p, inlines };
}

export function normalizeTextBody(body: TextBody): TextBody {
  const paragraphs = body.paragraphs.map(normalizeParagraph);
  return paragraphs.every((p, i) => p === body.paragraphs[i]) ? body : { ...body, paragraphs };
}

/** The slide, the layout or the master with normalized text, or itself when that changes nothing. */
export function normalizeSurface<T extends { elements: SlideElement[] }>(surface: T): T {
  const elements = mapElements(surface.elements, (el) => mapElementTextBodies(el, normalizeTextBody));
  return elements.every((el, i) => el === surface.elements[i]) ? surface : { ...surface, elements };
}

/** Normalizes all text of the document. The editor does it once, before the first edit. */
export function normalizeDeck(deck: Deck): Deck {
  return {
    ...deck,
    slides: deck.slides.map(normalizeSurface),
    ...(deck.masters && { masters: deck.masters.map(normalizeSurface) }),
    ...(deck.masterLayouts && { masterLayouts: deck.masterLayouts.map(normalizeSurface) }),
  };
}

/** 位置 pos の直前の文字の書式。段落の先頭なら直後の文字、空の段落なら段落末の書式。 */
export function styleAt(body: TextBody, pos: number): TextStyle {
  const { index, offset } = resolvePosition(body, pos);
  const p = body.paragraphs[index]!;
  let start = 0;
  let after: TextStyle | undefined;
  for (const inline of p.inlines) {
    const end = start + inlineLength(inline);
    if (offset > start && offset <= end) return inline.style;
    if (offset <= start && !after) after = inline.style;
    start = end;
  }
  return after ?? p.endStyle;
}

// Compile-time guards so adding a field to any branch of TextStyle, Color, ColorTransform, FontRef, or link forces sameStyle to update.
type KeysOfUnion<T> = T extends unknown ? keyof T : never;
type AssertExactKeys<T, K extends string> = [Exclude<KeysOfUnion<T>, K>, Exclude<K, KeysOfUnion<T>>] extends [never, never] ? true : never;
type _CheckedStyleKeys = [
  AssertExactKeys<
    TextStyle,
    | "lang"
    | "size"
    | "bold"
    | "italic"
    | "caps"
    | "underline"
    | "strike"
    | "baseline"
    | "characterSpacing"
    | "kerning"
    | "color"
    | "fonts"
    | "link"
  >,
  AssertExactKeys<Color, "kind" | "value" | "alpha" | "transforms">,
  AssertExactKeys<ColorTransform, "kind" | "value">,
  AssertExactKeys<TextStyle["fonts"], "latin" | "eastAsian">,
  AssertExactKeys<FontRef, "kind" | "value">,
  AssertExactKeys<TextLink, "url" | "slideId">,
];
const _styleKeysChecked: _CheckedStyleKeys = [true, true, true, true, true, true];
void _styleKeysChecked;

function sameColorTransforms(a: readonly ColorTransform[] | undefined, b: readonly ColorTransform[] | undefined): boolean {
  if (a === b) return true;
  if (!a || !b || a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) {
    if (a[i]!.kind !== b[i]!.kind || a[i]!.value !== b[i]!.value) return false;
  }
  return true;
}

export function sameStyle(a: TextStyle, b: TextStyle): boolean {
  // Inputs are validated against the TextStyle schema. Compare fields directly to avoid JSON canonicalization on every paragraph normalization.
  return (
    a === b ||
    (a.lang === b.lang &&
      a.size === b.size &&
      a.bold === b.bold &&
      a.italic === b.italic &&
      a.caps === b.caps &&
      a.underline === b.underline &&
      a.strike === b.strike &&
      a.baseline === b.baseline &&
      a.characterSpacing === b.characterSpacing &&
      a.kerning === b.kerning &&
      a.color.kind === b.color.kind &&
      a.color.value === b.color.value &&
      a.color.alpha === b.color.alpha &&
      sameColorTransforms(a.color.transforms, b.color.transforms) &&
      a.fonts.latin.kind === b.fonts.latin.kind &&
      a.fonts.latin.value === b.fonts.latin.value &&
      a.fonts.eastAsian.kind === b.fonts.eastAsian.kind &&
      a.fonts.eastAsian.value === b.fonts.eastAsian.value &&
      sameLink(a.link, b.link))
  );
}

export function canonicalJson(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(canonicalJson).join(",")}]`;
  if (value === null || typeof value !== "object") return JSON.stringify(value);
  const obj = value as Record<string, unknown>;
  return `{${Object.keys(obj)
    .filter((k) => obj[k] !== undefined)
    .sort()
    .map((k) => `${JSON.stringify(k)}:${canonicalJson(obj[k])}`)
    .join(",")}}`;
}

import { OperationError } from "./apply.ts";
import { deleteText, replaceTextRange } from "./commands.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Paragraph, SlideElement, TextBody } from "./drawing-view.ts";
import { elementTextBodies } from "./element-traits.ts";

export interface FindOptions {
  /** 大文字と小文字を区別する。 */
  matchCase?: boolean;
  /** 前後が英数字でないところだけに一致させる。和文には語の区切りがないので、和文の前後は区切りとして扱う。 */
  wholeWord?: boolean;
}

/** 一致した位置。slideId の中の本文（elementId・cellId・textSlot）か、発表者ノート（notes）のどちらか。 */
export type TextMatch = { slideId: string; from: number; to: number; text: string } & (
  | { elementId: string; cellId?: string; textSlot?: string; notes?: undefined }
  | { notes: true; elementId?: undefined; cellId?: undefined }
);

/** 段落の文字列。改行は本文の位置で1文字なので、位置が揃うように1文字で表す。 */
const paragraphText = (p: Paragraph) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join("");

/** 文字数を変えない小文字化。「İ」のように長さが変わる文字があると位置がずれるので、そのときは元の文字で比べる。 */
function folded(text: string): string {
  const lower = text.toLowerCase();
  return lower.length === text.length ? lower : text;
}

const WORD = /[\p{Script=Latin}\p{Nd}_]/u;

function occurrences(text: string, query: string, options: FindOptions): number[] {
  const source = options.matchCase ? text : folded(text);
  const target = options.matchCase ? query : folded(query);
  const found: number[] = [];
  for (let at = source.indexOf(target); at >= 0; at = source.indexOf(target, at + target.length)) {
    const before = text[at - 1],
      after = text[at + target.length];
    if (options.wholeWord && ((before && WORD.test(before)) || (after && WORD.test(after)))) continue;
    found.push(at);
  }
  return found;
}

function bodyMatches(body: TextBody, query: string, options: FindOptions): { from: number; to: number; text: string }[] {
  const out: { from: number; to: number; text: string }[] = [];
  let start = 0;
  for (const p of body.paragraphs) {
    const text = paragraphText(p);
    for (const at of occurrences(text, query, options))
      out.push({ from: start + at, to: start + at + query.length, text: text.slice(at, at + query.length) });
    start += text.length + 1;
  }
  return out;
}

/** 文書順に、スライドの本文・表のセル・発表者ノートから探す。ページ番号と自動の日付の枠は文字を変えられないので除く。 */
export function findText(deck: Deck, query: string, options: FindOptions = {}): TextMatch[] {
  if (!query) return [];
  const matches: TextMatch[] = [];
  for (const slide of deck.slides) {
    const visit = (elements: SlideElement[]): void => {
      for (const el of elements) {
        if (el.type === "group") visit(el.children);
        if (el.type === "shape" && (el.pageNumber || el.dateField)) continue;
        for (const { body, ...target } of elementTextBodies(el))
          for (const m of bodyMatches(body, query, options)) matches.push({ slideId: slide.id, ...target, ...m });
      }
    };
    visit(slide.elements);
    for (const at of occurrences(slide.notes, query, options))
      matches.push({ slideId: slide.id, notes: true, from: at, to: at + query.length, text: slide.notes.slice(at, at + query.length) });
  }
  return matches;
}

/**
 * 一致を置き換える。同じ本文の中は後ろから置き換えて、前の位置をずらさない。
 * 書式は一致の先頭の文字に合わせる。改行を含む置換はしない。
 */
export function replaceMatches(deck: Deck, matches: readonly TextMatch[], replacement: string): Operation[] {
  if (replacement.includes("\n")) throw new OperationError("invalid-replacement", "Replacement text must fit on one line.");
  const operations: Operation[] = [];
  const notes = new Map<string, string>();
  for (const match of [...matches].sort((a, b) => b.from - a.from)) {
    if (match.notes) {
      const current = notes.get(match.slideId) ?? deck.slides.find((s) => s.id === match.slideId)!.notes;
      notes.set(match.slideId, current.slice(0, match.from) + replacement + current.slice(match.to));
    } else if (replacement) {
      // replaceTextRange は位置の直前の文字に書式を合わせるので、一致の先頭の文字の直後で段落を作る。
      const [operation] = replaceTextRange(
        deck,
        match.elementId,
        match.from + 1,
        match.from + 1,
        replacement,
        match.cellId,
        match.textSlot,
      );
      if (operation?.type === "replaceText") operations.push({ ...operation, from: match.from, to: match.to });
    } else operations.push(...deleteText(deck, match.elementId, match.from, match.to, match.cellId, match.textSlot));
  }
  for (const [slideId, text] of notes) operations.push({ type: "setSlideProps", slideId, props: { notes: text } });
  return operations;
}

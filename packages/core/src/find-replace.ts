import { locateElement, OperationError } from "./apply.ts";
import { deleteText, replaceTextRange } from "./commands.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Paragraph, TextBody } from "./drawing-view.ts";
import { elementTextBodies, walkElements } from "./element-traits.ts";
import type { ExtensionRegistry } from "./extensions.ts";

export interface FindOptions {
  /** 大文字と小文字を区別する。 */
  matchCase?: boolean;
  /** 前後が英数字でないところだけに一致させる。和文には語の区切りがないので、和文の前後は区切りとして扱う。 */
  wholeWord?: boolean;
}

/**
 * The place of a match on the slide: in a text body (elementId, cellId and textSlot), in the data of a custom element, such
 * as the title of a chart (elementId and dataText, the place of the text among those that the extension names), or in the
 * notes.
 */
export type TextMatch = { slideId: string; from: number; to: number; text: string } & (
  | { elementId: string; cellId?: string; textSlot?: string; dataText?: undefined; notes?: undefined }
  | { elementId: string; dataText: number; cellId?: undefined; textSlot?: undefined; notes?: undefined }
  | { notes: true; elementId?: undefined; cellId?: undefined; textSlot?: undefined; dataText?: undefined }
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

const lineMatches = (text: string, query: string, options: FindOptions) =>
  occurrences(text, query, options).map((from) => ({ from, to: from + query.length, text: text.slice(from, from + query.length) }));

function bodyMatches(body: TextBody, query: string, options: FindOptions): { from: number; to: number; text: string }[] {
  const out: { from: number; to: number; text: string }[] = [];
  let start = 0;
  for (const p of body.paragraphs) {
    const text = paragraphText(p);
    for (const m of lineMatches(text, query, options)) out.push({ ...m, from: start + m.from, to: start + m.to });
    start += text.length + 1;
  }
  return out;
}

/**
 * Finds the text in the order of the document: in the text bodies, the cells of tables and the notes, and with the
 * extensions of the editor also in the data of custom elements, such as charts. It leaves out page numbers and automatic
 * dates, whose text cannot be replaced.
 */
export function findText(deck: Deck, query: string, options: FindOptions = {}, extensions?: ExtensionRegistry): TextMatch[] {
  if (!query) return [];
  const matches: TextMatch[] = [];
  for (const slide of deck.slides) {
    walkElements(slide.elements, (el) => {
      if (el.type === "shape" && (el.pageNumber || el.dateField)) return;
      for (const { body, ...target } of elementTextBodies(el))
        for (const m of bodyMatches(body, query, options)) matches.push({ slideId: slide.id, ...target, ...m });
      if (el.type === "custom")
        extensions?.mapText(el, (text, dataText) => {
          for (const m of lineMatches(text, query, options)) matches.push({ slideId: slide.id, elementId: el.id, dataText, ...m });
          return text;
        });
    });
    for (const m of lineMatches(slide.notes, query, options)) matches.push({ slideId: slide.id, notes: true, ...m });
  }
  return matches;
}

/**
 * Replaces the matches that findText returned for the deck, with the same extensions. The new text takes the format of the
 * first character of the match. Line breaks are refused.
 */
export function replaceMatches(
  deck: Deck,
  matches: readonly TextMatch[],
  replacement: string,
  extensions?: ExtensionRegistry,
): Operation[] {
  if (replacement.includes("\n")) throw new OperationError("invalid-replacement", "Replacement text must fit on one line.");
  const operations: Operation[] = [];
  const notes = new Map<string, string>();
  const inData = new Map<string, Extract<TextMatch, { dataText: number }>[]>();
  const replaced = (text: string, { from, to }: TextMatch) => text.slice(0, from) + replacement + text.slice(to);
  // From the last one back, so that the places of the others stay.
  for (const match of [...matches].sort((a, b) => b.from - a.from)) {
    if (match.notes) {
      const current = notes.get(match.slideId) ?? deck.slides.find((s) => s.id === match.slideId)!.notes;
      notes.set(match.slideId, replaced(current, match));
    } else if (match.dataText !== undefined) {
      const same = inData.get(match.elementId);
      if (same) same.push(match);
      else inData.set(match.elementId, [match]);
    } else if (replacement) {
      // replaceTextRange は位置の直前の文字に書式を合わせるので、一致の先頭の文字の直後で段落を作る。
      const [operation] = replaceTextRange(deck, match, match.from + 1, match.from + 1, replacement);
      if (operation?.type === "replaceText") operations.push({ ...operation, from: match.from, to: match.to });
    } else operations.push(...deleteText(deck, match, match.from, match.to));
  }
  for (const [elementId, changes] of inData) {
    const element = locateElement(deck, elementId)?.element;
    if (element?.type !== "custom") throw new OperationError("not-found", `Element of a match not found: ${elementId}`);
    const data = extensions?.mapText(element, (text, index) =>
      changes.reduce((next, match) => (match.dataText === index ? replaced(next, match) : next), text),
    );
    if (data === undefined) throw new OperationError("extension-data", `The extension of the element names no texts: ${elementId}`);
    operations.push({ type: "setCustomData", elementId, dataVersion: element.dataVersion, data });
  }
  for (const [slideId, text] of notes) operations.push({ type: "setSlideProps", slideId, props: { notes: text } });
  return operations;
}

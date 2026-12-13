import { getTextBody, OperationError } from "../apply.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck, Paragraph, TextBody } from "../drawing-view.ts";
import type { CommittedOperation, Conflict } from "../rebase.ts";
import { sameJson } from "../snapshot.ts";
import { extractText, fragmentLength, mapTextPosition, normalizeParagraph, replaceText, TextRangeError } from "../text.ts";

export function textTarget(op: { elementId: string; cellId?: string | undefined; textSlot?: string | undefined }): string {
  if (op.textSlot !== undefined) return `${op.elementId}/slot/${op.textSlot}`;
  return op.cellId === undefined ? op.elementId : `${op.elementId}/${op.cellId}`;
}

type TextOperation = Extract<Operation, { type: "replaceText" | "formatText" | "setParagraphProps" | "setTextBodyProps" }>;

interface Range {
  from: number;
  to: number;
  length: number;
  format: boolean;
  styleKeys: Set<string>;
}

function textRange(op: Operation): Range | undefined {
  if (op.type === "replaceText")
    return { from: op.from, to: op.to, length: fragmentLength(op.paragraphs), format: false, styleKeys: new Set() };
  if (op.type === "formatText")
    return { from: op.from, to: op.to, length: op.to - op.from, format: true, styleKeys: new Set(Object.keys(op.style)) };
  return undefined;
}

function overlaps(a: Range, b: Range): boolean {
  if (Math.max(a.from, b.from) < Math.min(a.to, b.to)) return true;
  const inside = (pos: number, r: Range) => r.from < pos && pos < r.to;
  return (a.from === a.to && inside(a.from, b)) || (b.from === b.to && inside(b.from, a));
}

/**
 * Moves the range r to where it is after the change by. A range does not take in text inserted at either of its ends.
 * Between two insertions at the same position, tie says whether r goes before or after by.
 */
function mapRange(r: Range, by: Range, tie: "before" | "after"): Range {
  if (by.format) return r;
  const collapsed = r.from === r.to;
  return {
    ...r,
    from: mapTextPosition(r.from, by, collapsed && tie === "before" ? -1 : 1),
    to: mapTextPosition(r.to, by, collapsed && tie === "after" ? 1 : -1),
  };
}

function body(deck: Deck, op: TextOperation): TextBody | undefined {
  try {
    return getTextBody(deck, op.elementId, op.cellId, op.textSlot);
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    return undefined;
  }
}

/** A range [from, to) of the latest text that holds what was [baseFrom, baseTo) at the proposal's version. */
interface Region {
  from: number;
  to: number;
  baseFrom: number;
  baseTo: number;
}

/**
 * The regions that a sequence of edits wrote, as one set of disjoint replacements of the earlier text. Edits that
 * overlap or touch join into one region.
 */
function compose(edits: readonly Range[]): Region[] {
  let regions: Region[] = [];
  const toBase = (pos: number) => regions.reduce((p, r) => (r.to <= pos ? p - (r.to - r.from) + (r.baseTo - r.baseFrom) : p), pos);
  for (const edit of edits) {
    const delta = edit.length - (edit.to - edit.from);
    const touching = regions.filter((r) => r.to >= edit.from && r.from <= edit.to);
    const first = touching[0];
    const last = touching.at(-1);
    const from = Math.min(edit.from, first?.from ?? edit.from);
    const to = Math.max(edit.to, last?.to ?? edit.to);
    const baseFrom = first && first.from <= edit.from ? first.baseFrom : toBase(edit.from);
    const baseTo = last && last.to >= edit.to ? last.baseTo : toBase(edit.to);
    regions = [
      ...regions.filter((r) => r.to < edit.from),
      { from, to: to + delta, baseFrom, baseTo },
      ...regions.filter((r) => r.from > edit.to).map((r) => ({ ...r, from: r.from + delta, to: r.to + delta })),
    ];
  }
  return regions;
}

/** A fragment's paragraphs as replaceText reads them: only the inlines of the first, all of the others. */
function fragmentValue(paragraphs: readonly Paragraph[]) {
  return paragraphs.map((p, i) => (i ? normalizeParagraph(p) : normalizeParagraph(p).inlines));
}

function units(paragraphs: readonly Paragraph[]) {
  return paragraphs.map((p) =>
    p.inlines.flatMap((i) => (i.type === "text" ? [...i.text].map((ch) => ({ ch, style: i.style })) : [{ ch: "\n", style: i.style }])),
  );
}

/**
 * The style properties that differ between two fragments that differ only in the style of their characters, or
 * undefined when they differ otherwise.
 */
function styleChange(before: readonly Paragraph[], after: readonly Paragraph[]): Set<string> | undefined {
  if (before.length !== after.length) return undefined;
  if (before.some((p, i) => i && !sameJson({ ...p, inlines: [] }, { ...after[i]!, inlines: [] }))) return undefined;
  const [a, b] = [units(before), units(after)];
  const keys = new Set<string>();
  for (const [i, line] of a.entries()) {
    const other = b[i]!;
    if (line.length !== other.length) return undefined;
    for (const [j, unit] of line.entries()) {
      if (unit.ch !== other[j]!.ch) return undefined;
      const [x, y] = [unit.style as Record<string, unknown>, other[j]!.style as Record<string, unknown>];
      for (const key of new Set([...Object.keys(x), ...Object.keys(y)])) if (!sameJson(x[key], y[key])) keys.add(key);
    }
  }
  return keys;
}

/**
 * Each position of a fragment as a string to compare: a UTF-16 code unit with its style, another inline, or the break
 * before a paragraph with that paragraph's properties. split says where a boundary would cut a surrogate pair.
 */
function positions(paragraphs: readonly Paragraph[]) {
  const keys: string[] = [];
  const split: boolean[] = [];
  for (const [i, p] of paragraphs.entries()) {
    const paragraph = normalizeParagraph(p);
    if (i) keys.push(JSON.stringify({ ...paragraph, inlines: [] }));
    for (const inline of paragraph.inlines) {
      if (inline.type !== "text") keys.push(JSON.stringify(inline));
      else
        for (let k = 0; k < inline.text.length; k++) {
          const code = inline.text.charCodeAt(k);
          split[keys.length] = code >= 0xdc00 && code <= 0xdfff && k > 0;
          keys.push(JSON.stringify([inline.text[k], inline.style]));
        }
    }
  }
  return { keys, split };
}

/**
 * How many positions at the start and at the end of a changed region kept their value, as when an edit was undone
 * and another one made next to it. Values cannot say where in a run of equal characters the change happened ("l" to
 * "ll"), so only what keeps its value both when the start is matched first and when the end is matched first counts.
 */
function unchangedEnds(before: readonly Paragraph[], after: readonly Paragraph[]): [number, number] {
  const [a, b] = [positions(before), positions(after)];
  const [m, n] = [a.keys.length, b.keys.length];
  const common = (limit: number, fromStart: boolean) => {
    let count = 0;
    while (count < limit && (fromStart ? a.keys[count] === b.keys[count] : a.keys[m - 1 - count] === b.keys[n - 1 - count])) count++;
    return count;
  };
  const limit = Math.min(m, n);
  const [startFirst, endFirst] = [common(limit, true), common(limit, false)];
  let start = Math.min(startFirst, common(limit - endFirst, true));
  let end = Math.min(endFirst, common(limit - startFirst, false));
  while (start > 0 && (a.split[start] || b.split[start])) start--;
  while (end > 0 && (a.split[m - end] || b.split[n - end])) end--;
  return [start, end];
}

interface Changes {
  /** The text changed in a way that the concurrent edits do not explain, so no offset can be mapped. */
  rewritten: boolean;
  /** A paragraph property changed, which a replacement of text could overwrite. */
  paragraphs: boolean;
  /** Characters or paragraph breaks were replaced, which can shift which paragraph an index names. */
  reshaped: boolean;
  /** The changed ranges, from the end of the text to its start, so that each one addresses the proposal's version. */
  ranges: Range[];
}

/**
 * How a text changed between the proposal's version and the latest one. Values cannot say where a change happened
 * ("aa" to "aaa"), so the ranges come from the concurrent edits of this text. The values decide what counts: a range
 * that has its earlier value again, as after an undo, did not change, and edits that do not explain the latest text,
 * as when the element was replaced by one with other text, leave the text rewritten as a whole. Edits that touch join
 * into one region, so the ends of a region that kept their value are left out of it.
 */
function analyse(base: TextBody | undefined, latest: TextBody | undefined, edits: readonly Range[]): Changes {
  const none: Changes = { rewritten: false, paragraphs: false, reshaped: false, ranges: [] };
  if (!base || (latest && sameJson(base.paragraphs, latest.paragraphs))) return none;
  if (!latest) return { ...none, rewritten: true };
  const regions = compose(edits);
  let expected = base;
  try {
    for (const r of regions.toReversed()) expected = replaceText(expected, r.baseFrom, r.baseTo, extractText(latest, r.from, r.to));
  } catch (error) {
    if (!(error instanceof TextRangeError)) throw error;
    return { ...none, rewritten: true };
  }
  const [want, have] = [expected.paragraphs.map(normalizeParagraph), latest.paragraphs.map(normalizeParagraph)];
  if (want.length !== have.length || want.some((p, i) => !sameJson(p.inlines, have[i]!.inlines))) return { ...none, rewritten: true };
  const paragraphs = want.some((p, i) => !sameJson({ ...p, inlines: [] }, { ...have[i]!, inlines: [] }));
  const ranges: Range[] = [];
  for (const region of regions.toReversed()) {
    const slices = (r: Region) => [extractText(base, r.baseFrom, r.baseTo), extractText(latest, r.from, r.to)] as const;
    const [whole, wholeAfter] = slices(region);
    if (sameJson(fragmentValue(whole), fragmentValue(wholeAfter))) continue;
    const [start, end] = unchangedEnds(whole, wholeAfter);
    const r = { from: region.from + start, to: region.to - end, baseFrom: region.baseFrom + start, baseTo: region.baseTo - end };
    if (r.from === r.to && r.baseFrom === r.baseTo) continue;
    const [before, after] = slices(r);
    const styleKeys = styleChange(before, after);
    ranges.push({ from: r.baseFrom, to: r.baseTo, length: r.to - r.from, format: !!styleKeys, styleKeys: styleKeys ?? new Set() });
  }
  return { rewritten: false, paragraphs, reshaped: ranges.some((r) => !r.format), ranges };
}

/**
 * Maps the proposal's text operations onto the latest text. Each side is projected through the other, and later
 * operations in the proposal address the text after its earlier edits.
 */
export function textTransform(base: Deck, latest: Deck, concurrent: readonly CommittedOperation[]) {
  const states = new Map<string, Changes>();
  const changes = (op: TextOperation) => {
    const target = textTarget(op);
    let state = states.get(target);
    if (!state) {
      const edits = concurrent.flatMap(({ op: c }) =>
        (c.type === "replaceText" || c.type === "formatText") && textTarget(c) === target ? [textRange(c)!] : [],
      );
      state = analyse(body(base, op), body(latest, op), edits);
      states.set(target, state);
    }
    return state;
  };
  return (op: Operation, index: number): Operation | Conflict => {
    if (op.type !== "replaceText" && op.type !== "formatText" && op.type !== "setParagraphProps") return op;
    const target = textTarget(op);
    const state = changes(op);
    if (state.rewritten) return { index, code: "concurrent-edit", message: `The text was replaced as a whole concurrently: ${target}` };
    if (op.type === "setParagraphProps")
      return state.reshaped ? { index, code: "concurrent-edit", message: `Overlapping edits to text in ${target}.` } : op;
    if (op.type === "replaceText" && state.paragraphs)
      return { index, code: "concurrent-edit", message: `A paragraph property changed concurrently: ${target}` };
    let range = textRange(op)!;
    const ranges = state.ranges;
    for (const [i, other] of ranges.entries()) {
      if (overlaps(range, other)) {
        if (range.format && other.format) {
          const shared = [...range.styleKeys].filter((key) => other.styleKeys.has(key));
          if (!shared.length || range.from === range.to || other.from === other.to) continue;
          return {
            index,
            code: "concurrent-edit",
            message: `The same characters were formatted concurrently: ${target} (${shared.join(", ")})`,
          };
        }
        return { index, code: "text-overlap", message: `The same text range was changed concurrently: ${target}` };
      }
      ranges[i] = mapRange(other, range, "before");
      range = mapRange(range, other, "after");
    }
    return { ...op, from: range.from, to: range.to };
  };
}

// The changes of a proposal in words (R3), including those a slide does not show, such as notes, the order of the
// slides and the theme. Everything here is the difference between the current document and the result, so a place that
// several revisions rewrote appears once, as it would end up.

import type { Color, Deck, Fill, FontRef, Paragraph, Slide, SlideElement, TextBody, TextStyle } from "@ptica/core/app-api";
import { sameJson } from "@ptica/core/engine";
import { THEME_COLOR_LABELS } from "../color-picker.ts";
import { OPAQUE } from "../units.ts";
import type { ReviewInput, ReviewUnit } from "./review-input.ts";

/**
 * One line of the list: what changed, from what, to what. A line without `from` is an addition, a removal, or a change
 * that the line names without its values, such as 書式や位置. A line with `from` stands for one value.
 */
export interface ReviewRow {
  what: string;
  from?: string;
  to: string;
  /** The step of a chain that made the change, counted from 1 (K3-9). */
  step?: number;
}

/** A row with the number of values it stands for, which the rule for a small card counts (L8). */
interface Change extends ReviewRow {
  values: number;
}

/** The elements to outline: a solid outline for a changed one, a dashed one for an added one (R2). */
interface ChangedElements {
  changed: Set<string>;
  added: Set<string>;
  /** The elements the result no longer has. Nothing outlines them; a card reads them to see how large the change is. */
  removed: Set<string>;
}

const NONE = "（なし）";

/** A time of day as the review and the list write it, such as 10:42, on the clock of the person reading it. */
export function clockTime(at: number): string {
  const time = new Date(at);
  return `${String(time.getHours()).padStart(2, "0")}:${String(time.getMinutes()).padStart(2, "0")}`;
}

function plainText(body: TextBody | null | undefined): string {
  if (!body) return "";
  return body.paragraphs
    .map((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")).join(""))
    .join("\n")
    .trim();
}

/** The text bodies of an element: a shape's text, the cells of a table, the named texts of a custom element. */
function bodiesOf(element: SlideElement): TextBody[] {
  if (element.type === "table") return element.cells.map((cell) => cell.text);
  if (element.type === "custom") return Object.values(element.textSlots ?? {});
  return "text" in element && element.text ? [element.text] : [];
}

/** The text in an element. A table joins the text of its cells. */
function elementText(element: SlideElement): string {
  return bodiesOf(element)
    .map((body) => plainText(body))
    .join(" ");
}

/** What to call an element: its role when it has one, otherwise its kind. */
function elementLabel(element: SlideElement): string {
  if (element.role === "title") return "見出し";
  if (element.role === "subtitle") return "サブタイトル";
  if (element.role === "body") return "本文";
  switch (element.type) {
    case "image":
      return "画像";
    case "table":
      return "表";
    case "group":
      return "グループ";
    case "custom":
      return "図";
    default:
      return elementText(element) ? "テキスト" : "図形";
  }
}

function shorten(text: string, limit = 60): string {
  const line = text.replace(/\s+/g, " ").trim();
  return line.length > limit ? `${line.slice(0, limit)}…` : line;
}

/** Every element of a slide, including those inside groups. */
function elementsOf(slide: Slide): SlideElement[] {
  const out: SlideElement[] = [];
  const walk = (elements: readonly SlideElement[]) => {
    for (const element of elements) {
      out.push(element);
      if (element.type === "group") walk(element.children);
    }
  };
  walk(slide.elements);
  return out;
}

export function findSlide(deck: Deck, slideId: string): Slide | undefined {
  return deck.slides.find((slide) => slide.id === slideId);
}

/**
 * What became of the proposal a continuation builds on, as the review's notice (B3) and the list's rebuild card say
 * it: 土台の提案「…」が改訂されたため.
 */
export const BASE_CHANGE: Record<"revised" | "partially-accepted" | "needs-rebuild" | "accepted", string> = {
  revised: "が改訂された",
  "partially-accepted": "の一部だけを反映した",
  "needs-rebuild": "が作り直しになった",
  accepted: "を反映した結果に合わなくなった",
};

/** What a review is titled: a chain by its steps (K3), any other proposal by its own title. */
export function reviewTitle(input: Pick<ReviewInput, "kind" | "title" | "proposals">): string {
  return input.kind === "chain" ? `続きの提案（${input.proposals.length}件）` : input.title;
}

/** The number of a slide, counted from 1, or 0 when the deck does not hold it. */
export function slideNumber(deck: Deck, slideId: string): number {
  return deck.slides.findIndex((slide) => slide.id === slideId) + 1;
}

/** The text of the slide's title, or of its first element with text. */
function slideTitle(slide: Slide | undefined): string {
  if (!slide) return "";
  const elements = elementsOf(slide);
  const title = elements.find((element) => element.role === "title");
  return shorten(elementText(title ?? elements.find((element) => elementText(element)) ?? elements[0] ?? ({} as SlideElement)) || "", 24);
}

/**
 * The name of a unit, which names the same thing in the list, in the index and in the card. The order of the slides
 * goes by that name alone, since its rows and its slides show which slides moved. A slide is named as the result has
 * it, or with `current` as the document has it now, as a comparison names it, whose results differ (K2).
 */
export function unitLabel(before: Deck, after: Deck, unit: ReviewUnit, current = false): string {
  const members = unit.members.includes("order") ? unit.members.filter((member) => !member.startsWith("slide:")) : unit.members;
  return members
    .map((member) => {
      if (member === "order") return "スライドの順序";
      if (member === "deck") return "テーマ・レイアウト";
      const id = member.slice("slide:".length);
      const deck = (current && findSlide(before, id)) || !findSlide(after, id) ? before : after;
      const number = slideNumber(deck, id);
      const title = slideTitle(findSlide(deck, id));
      const name = number ? `スライド${number}` : "スライド";
      return title ? `${name}「${title}」` : name;
    })
    .join(" ・ ");
}

/** The slides of a unit, in the order of the result; a deleted slide follows in the order it had. */
export function unitSlides(before: Deck, after: Deck, unit: ReviewUnit): string[] {
  const ids = unit.members.filter((member) => member.startsWith("slide:")).map((member) => member.slice("slide:".length));
  const rank = (id: string) => slideNumber(after, id) || slideNumber(before, id) + after.slides.length || 0;
  return [...ids].sort((a, b) => rank(a) - rank(b));
}

/** The elements to outline in the result of a slide. An element that only moved in front of or behind others is changed. */
export function changedElements(before: Deck, after: Deck, slideId: string): ChangedElements {
  const result: ChangedElements = { changed: new Set(), added: new Set(), removed: new Set() };
  const source = findSlide(before, slideId),
    target = findSlide(after, slideId);
  if (!target) return result;
  const old = new Map(source ? elementsOf(source).map((element) => [element.id, element]) : []);
  for (const element of elementsOf(target)) {
    const previous = old.get(element.id);
    if (!previous) result.added.add(element.id);
    else if (previous !== element && !sameJson(previous, element)) result.changed.add(element.id);
    old.delete(element.id);
  }
  for (const id of old.keys()) result.removed.add(id);
  if (source) for (const move of stackMoves(source, target)) result.changed.add(move.element.id);
  return result;
}

/** An element that the result puts in front of or behind others, with its place among them before and after. */
interface StackMove {
  element: SlideElement;
  from: number;
  to: number;
  /** How many elements share its place in the stack, counting only those both documents have. */
  of: number;
}

/**
 * The elements whose place in the stacking order changed, in each group and on the slide itself. Of the elements both
 * documents have, the longest run that keeps its order stays; the others moved. Where two runs are as long, as when
 * two elements swap, the one that was further back is the one that moved, as bringing it to the front moves it.
 */
function stackMoves(source: Slide, target: Slide): StackMove[] {
  const moves: StackMove[] = [];
  const walk = (from: readonly SlideElement[], to: readonly SlideElement[]) => {
    const ids = new Set(from.map((element) => element.id));
    const now = to.filter((element) => ids.has(element.id));
    const kept = new Set(now.map((element) => element.id));
    const was = from.filter((element) => kept.has(element.id));
    const stays = longestKept(
      was.map((element) => element.id),
      now.map((element) => element.id),
    );
    for (const [index, element] of now.entries())
      if (!stays.has(element.id)) moves.push({ element, from: was.findIndex((e) => e.id === element.id), to: index, of: now.length });
    for (const element of to) {
      const previous = from.find((candidate) => candidate.id === element.id);
      if (element.type === "group" && previous?.type === "group") walk(previous.children, element.children);
    }
  };
  walk(source.elements, target.elements);
  return moves;
}

/** The ids of a longest common subsequence of two orders of the same ids. On a tie the earlier ids of `a` are left out. */
function longestKept(a: readonly string[], b: readonly string[]): Set<string> {
  const lengths = Array.from({ length: a.length + 1 }, () => new Array<number>(b.length + 1).fill(0));
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      lengths[i]![j] = a[i] === b[j] ? lengths[i + 1]![j + 1]! + 1 : Math.max(lengths[i + 1]![j]!, lengths[i]![j + 1]!);
  const kept = new Set<string>();
  for (let i = 0, j = 0; i < a.length && j < b.length; ) {
    if (a[i] === b[j]) {
      kept.add(a[i]!);
      i++;
      j++;
    } else if (lengths[i + 1]![j]! >= lengths[i]![j + 1]!) i++;
    else j++;
  }
  return kept;
}

/** A place in the stacking order as the list writes it: 最背面, 最前面, or 背面から3番目. */
function stackPlace(index: number, count: number): string {
  if (index === count - 1) return "最前面";
  return index === 0 ? "最背面" : `背面から${index + 1}番目`;
}

/**
 * The whole of a proposal that one card can show and apply on its own: one slide that stays, with at most three
 * values changed and nothing added or removed, each value shown with what it was and what it becomes (L7, L8). A row
 * that names a change without its values, such as 書式や位置, leaves the proposal to the review, so that the card never
 * applies more than it shows. Undefined when the proposal is larger than that.
 */
export function cardRows(before: Deck, after: Deck, unit: ReviewUnit): ReviewRow[] | undefined {
  const member = unit.members.length === 1 ? unit.members[0]! : "";
  if (!member.startsWith("slide:")) return undefined;
  const slideId = member.slice("slide:".length);
  if (!findSlide(before, slideId) || !findSlide(after, slideId)) return undefined;
  const marks = changedElements(before, after, slideId);
  if (marks.added.size || marks.removed.size) return undefined;
  const changes = unitChanges(before, after, unit);
  if (changes.some((change) => change.from === undefined)) return undefined;
  const values = changes.reduce((sum, change) => sum + change.values, 0);
  return values && values <= 3 ? changes.map(row) : undefined;
}

/**
 * The values of an element that a line of its own describes: everything but the elements a group holds, which have
 * lines of their own, and with `withoutText` everything but its text, which lines of their own describe too.
 */
function ownValues(element: SlideElement, withoutText: boolean): object {
  const { children: _children, ...own } = element as SlideElement & { children?: unknown };
  if (!withoutText) return own;
  const { text: _text, textSlots: _slots, ...rest } = own as typeof own & { text?: unknown; textSlots?: unknown };
  if (element.type !== "table") return rest;
  return { ...rest, cells: element.cells.map(({ text: _cellText, ...cell }) => cell) };
}

/** The number of top-level values that differ between two objects. */
function differingValues(from: object, to: object): number {
  const a = from as Record<string, unknown>,
    b = to as Record<string, unknown>;
  return [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((key) => !sameJson(a[key], b[key])).length;
}

function elementChanges(before: Deck, after: Deck, slideId: string): Change[] {
  const changes: Change[] = [];
  const source = findSlide(before, slideId),
    target = findSlide(after, slideId);
  const old = new Map(source ? elementsOf(source).map((element) => [element.id, element]) : []);
  const now = new Map(target ? elementsOf(target).map((element) => [element.id, element]) : []);
  for (const element of now.values()) {
    const previous = old.get(element.id);
    if (!previous) {
      changes.push({ what: `${elementLabel(element)}の追加`, to: shorten(elementText(element)) || "—", values: 1 });
      continue;
    }
    if (previous === element || sameJson(previous, element)) continue;
    const label = elementLabel(element);
    const from = elementText(previous),
      to = elementText(element);
    if (from !== to) changes.push({ what: `${label}の文字`, from: shorten(from) || NONE, to: shorten(to) || NONE, values: 1 });
    changes.push(...textFormatChanges(label, bodiesOf(previous), bodiesOf(element), from !== to));
    changes.push(...ownChanges(label, ownValues(previous, true), ownValues(element, true)));
  }
  for (const element of old.values())
    if (!now.has(element.id)) changes.push({ what: `${elementLabel(element)}の削除`, to: shorten(elementText(element)) || "—", values: 1 });
  if (source && target)
    for (const move of stackMoves(source, target))
      changes.push({
        what: `${elementLabel(move.element)}の重なり順`,
        from: stackPlace(move.from, move.of),
        to: stackPlace(move.to, move.of),
        values: 1,
      });
  return changes;
}

/** A value that a line names, with how to write it. A value it cannot write is counted and named without its values. */
interface ValueName<T> {
  name: string;
  write?: (value: T) => string | undefined;
}

const SHOWN = (on: boolean) => (on ? "あり" : "なし");

function colorName(color: Color): string {
  const name = color.kind === "rgb" ? `#${color.value}` : THEME_COLOR_LABELS[color.value];
  const toned = color.transforms?.length ? `${name}（調整あり）` : name;
  return color.alpha !== undefined && color.alpha < OPAQUE ? `${toned}・不透明度${color.alpha / 1000}%` : toned;
}

function fontName(font: FontRef): string {
  if (font.kind === "name") return font.value;
  return font.value === "major" ? "テーマの見出し" : "テーマの本文";
}

/** The text format values a line names, in the words of the format panel. */
const STYLE_NAMES: { [K in keyof TextStyle]-?: ValueName<NonNullable<TextStyle[K]>> } = {
  size: { name: "文字サイズ", write: (size) => `${size / 100}pt` },
  color: { name: "文字色", write: colorName },
  bold: { name: "太字", write: SHOWN },
  italic: { name: "斜体", write: SHOWN },
  underline: { name: "下線", write: (line) => ({ none: "なし", single: "一重", double: "二重" })[line] },
  strike: { name: "取り消し線", write: SHOWN },
  fonts: {
    name: "フォント",
    write: ({ latin, eastAsian }) =>
      sameJson(latin, eastAsian) ? fontName(latin) : `${fontName(eastAsian)}（日本語）、${fontName(latin)}（欧文）`,
  },
  kerning: { name: "文字の書式" },
  lang: { name: "文字の書式" },
  caps: { name: "文字の書式" },
  baseline: { name: "文字の書式" },
  characterSpacing: { name: "文字の書式" },
  link: { name: "文字の書式" },
};

const PARAGRAPH_NAMES: { [K in keyof Omit<Paragraph, "inlines" | "endStyle">]-?: ValueName<NonNullable<Paragraph[K]>> } = {
  align: { name: "横揃え", write: (align) => ({ left: "左", center: "中央", right: "右", justify: "両端" })[align] },
  latinLineBreak: { name: "段落の書式" },
  level: { name: "段落の書式" },
  marginLeft: { name: "段落の書式" },
  indent: { name: "段落の書式" },
  lineSpacing: { name: "段落の書式" },
  spaceBefore: { name: "段落の書式" },
  spaceAfter: { name: "段落の書式" },
  bullet: { name: "段落の書式" },
  tabs: { name: "段落の書式" },
  defaultTabSize: { name: "段落の書式" },
};

const BODY_NAMES: { [K in keyof Omit<TextBody, "paragraphs">]-?: ValueName<NonNullable<TextBody[K]>> } = {
  anchor: { name: "縦揃え", write: (anchor) => ({ top: "上", middle: "中央", bottom: "下" })[anchor] },
  insets: { name: "テキストボックスの設定" },
  wrap: { name: "テキストボックスの設定" },
  vertical: { name: "テキストボックスの設定" },
  autofit: { name: "テキストボックスの設定" },
  paragraphSpacingAtEdges: { name: "テキストボックスの設定" },
};

/** The values the element itself has that a line names with its values. The rest is named as 書式や位置. */
const ELEMENT_NAMES: Record<string, ValueName<never>> = {
  fill: {
    name: "塗りつぶし",
    write: (fill: Fill) => (fill.kind === "none" ? "なし" : fill.kind === "solid" ? colorName(fill.color) : undefined),
  },
};

/**
 * One line for each value that differs between two lists of values, such as the styles of every run of a text. A value
 * is written before and after when each side has one value and both can be written; one that a range of the text
 * changed, or that cannot be written, gets a line without its values. Values that share a name share that line.
 */
function valueChanges<T extends object>(
  label: string,
  names: Partial<Record<keyof T & string, ValueName<never>>>,
  from: readonly T[],
  to: readonly T[],
): Change[] {
  const changes: Change[] = [];
  const unwritten = new Map<string, number>();
  for (const key of Object.keys(names) as (keyof T & string)[]) {
    // The values a side has, each once and in a fixed order, so that only a value that differs makes a line.
    const distinct = (values: readonly T[]) =>
      [...new Map(values.map((value) => [JSON.stringify(value[key] ?? null), value[key]]))].sort(([a], [b]) =>
        a < b ? -1 : a > b ? 1 : 0,
      );
    const was = distinct(from).map(([, value]) => value),
      now = distinct(to).map(([, value]) => value);
    if (
      sameJson(
        distinct(from).map(([json]) => json),
        distinct(to).map(([json]) => json),
      )
    )
      continue;
    const { name, write } = names[key]!;
    const wrote = (values: unknown[]) =>
      values.length === 1 && values[0] !== undefined && values[0] !== null ? write?.(values[0] as never) : undefined;
    // A whole text that had several values and now has one says that it was mixed, which is what the person saw.
    const before = was.length > 1 && now.length === 1 ? "混在" : wrote(was);
    const after = wrote(now);
    if (before !== undefined && after !== undefined && before !== after)
      changes.push({ what: `${label}の${name}`, from: before, to: after, values: 1 });
    else unwritten.set(name, (unwritten.get(name) ?? 0) + 1);
  }
  for (const [name, values] of unwritten) changes.push({ what: `${label}の${name}`, to: "変更", values });
  return changes;
}

/**
 * What changed in the format of an element's text, one value at a time (L8): the text box, the paragraphs and the
 * characters. A difference none of those values tells, such as the format of an empty line's end, gets a line of its
 * own, so that every change has a line.
 */
function textFormatChanges(label: string, from: readonly TextBody[], to: readonly TextBody[], textChanged: boolean): Change[] {
  const residual: Change[] = textChanged || sameJson(from, to) ? [] : [{ what: `${label}の文字の書式`, to: "変更", values: 1 }];
  // A text that one side does not have comes or goes with its format, which the line of the text tells.
  if (!from.length || !to.length) return residual;
  const paragraphs = (bodies: readonly TextBody[]) => bodies.flatMap((body) => body.paragraphs);
  const styles = (bodies: readonly TextBody[]) => {
    const runs = paragraphs(bodies).flatMap((paragraph) =>
      paragraph.inlines.flatMap((inline) => (inline.type === "text" ? [inline.style] : [])),
    );
    return runs.length ? runs : paragraphs(bodies).map((paragraph) => paragraph.endStyle);
  };
  const changes = [
    ...valueChanges(label, BODY_NAMES, from, to),
    ...valueChanges(label, PARAGRAPH_NAMES, paragraphs(from), paragraphs(to)),
    ...valueChanges(label, STYLE_NAMES, styles(from), styles(to)),
  ];
  return changes.length ? changes : residual;
}

/** What changed in the element's own values, which are its place, size, fill, line and the like. */
function ownChanges(label: string, from: object, to: object): Change[] {
  const a = from as Record<string, unknown>,
    b = to as Record<string, unknown>;
  const keys = [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((key) => !sameJson(a[key], b[key]));
  const named = keys.filter((key) => key in ELEMENT_NAMES);
  const changes = valueChanges(label, Object.fromEntries(named.map((key) => [key, ELEMENT_NAMES[key]!])), [a], [b]);
  const rest = keys.length - named.length;
  if (rest) changes.push({ what: label, to: "書式や位置", values: rest });
  return changes;
}

/** The name of a layout of the deck, as the layout menus write it. */
function layoutName(deck: Deck, id: string | undefined): string {
  return deck.masterLayouts?.find((layout) => layout.id === id)?.name ?? NONE;
}

/** The parts of a slide that the list names one by one. The rest of a slide is named as スライドの設定. */
const SLIDE_PARTS = new Set(["id", "elements", "notes", "background", "masterLayoutId", "hidden", "hideMasterGraphics"]);

/** What changed on a slide itself, as opposed to its elements and its notes. */
function slideChanges(before: Deck, after: Deck, source: Slide, target: Slide): Change[] {
  const changes: Change[] = [];
  if (!sameJson(source.background, target.background)) changes.push({ what: "背景", to: "変更", values: 1 });
  if (source.masterLayoutId !== target.masterLayoutId)
    changes.push({
      what: "レイアウト",
      from: layoutName(before, source.masterLayoutId),
      to: layoutName(after, target.masterLayoutId),
      values: 1,
    });
  const shown = (hidden: boolean | undefined) => (hidden ? "非表示" : "表示");
  if (!!source.hidden !== !!target.hidden)
    changes.push({ what: "スライドの表示", from: shown(source.hidden), to: shown(target.hidden), values: 1 });
  if (!!source.hideMasterGraphics !== !!target.hideMasterGraphics)
    changes.push({ what: "マスターの図形", from: shown(source.hideMasterGraphics), to: shown(target.hideMasterGraphics), values: 1 });
  const rest = (slide: Slide) => Object.fromEntries(Object.entries(slide).filter(([key]) => !SLIDE_PARTS.has(key)));
  const values = differingValues(rest(source), rest(target));
  if (values) changes.push({ what: "スライドの設定", to: "変更", values });
  return changes;
}

/** The parts of a deck that the list names one by one. The slides have units of their own, and assets come with them. */
const DECK_PARTS = new Set(["slides", "assets", "theme", "masters", "masterLayouts", "slideSize", "sections"]);

function deckChanges(before: Deck, after: Deck): Change[] {
  const changes: Change[] = [];
  if (!sameJson(before.theme, after.theme)) changes.push({ what: "テーマ", to: "配色や書体の変更", values: 1 });
  if (!sameJson(before.masters ?? [], after.masters ?? []) || !sameJson(before.masterLayouts ?? [], after.masterLayouts ?? []))
    changes.push({ what: "レイアウト", to: "原本の変更", values: 1 });
  if (!sameJson(before.slideSize, after.slideSize)) changes.push({ what: "スライドのサイズ", to: "変更", values: 1 });
  if (!sameJson(before.sections ?? [], after.sections ?? [])) changes.push({ what: "セクション", to: "変更", values: 1 });
  const rest = (deck: Deck) => Object.fromEntries(Object.entries(deck).filter(([key]) => !DECK_PARTS.has(key)));
  const values = differingValues(rest(before), rest(after));
  if (values || !changes.length) changes.push({ what: "文書の設定", to: "変更", values: Math.max(values, 1) });
  return changes;
}

function orderChange(before: Deck, after: Deck): Change {
  const order = (deck: Deck) => deck.slides.map((slide) => slideNumber(before, slide.id) || "新").join(" → ");
  return { what: "スライドの順序", from: order(before), to: order(after), values: 1 };
}

function unitChanges(before: Deck, after: Deck, unit: ReviewUnit): Change[] {
  const changes: Change[] = [];
  for (const member of unit.members) {
    if (member === "deck") {
      changes.push(...deckChanges(before, after));
      continue;
    }
    if (member === "order") {
      changes.push(orderChange(before, after));
      continue;
    }
    const id = member.slice("slide:".length);
    const source = findSlide(before, id),
      target = findSlide(after, id);
    if (!source && target) changes.push({ what: "スライドの追加", to: `スライド${slideNumber(after, id)}`, values: 1 });
    if (source && !target) changes.push({ what: "スライドの削除", to: `スライド${slideNumber(before, id)}`, values: 1 });
    if (source && target) changes.push(...slideChanges(before, after, source, target));
    changes.push(...elementChanges(before, after, id));
    const fromNotes = source?.notes ?? "",
      toNotes = target?.notes ?? "";
    if (fromNotes !== toNotes) changes.push({ what: "ノート", from: shorten(fromNotes) || NONE, to: shorten(toNotes) || NONE, values: 1 });
  }
  return changes;
}

function row({ values: _values, ...rest }: Change): ReviewRow {
  return rest;
}

/** The changes of one unit, one line each. Every change that the unit makes has a line. */
export function describeUnit(before: Deck, after: Deck, unit: ReviewUnit): ReviewRow[] {
  return unitChanges(before, after, unit).map(row);
}

/**
 * The changes of one unit of a chain, step by step: what each proposal of the chain changed on top of the one before
 * it, numbered with its step (K3-9). `steps` holds the document after each step, oldest first.
 */
export function describeSteps(before: Deck, steps: readonly Deck[], unit: ReviewUnit): ReviewRow[] {
  return steps.flatMap((after, index) =>
    describeUnit(index ? steps[index - 1]! : before, after, unit).map((change) => ({ ...change, step: index + 1 })),
  );
}

/** What a unit is in a document, for telling whether a revision changed it (R12). */
export function unitContent(deck: Deck, unit: ReviewUnit): unknown[] {
  return unit.members.map((member) => {
    if (member === "order") return deck.slides.map((slide) => slide.id);
    if (member === "deck") return { ...deck, slides: undefined };
    return findSlide(deck, member.slice("slide:".length)) ?? null;
  });
}

/**
 * The parts of a slide that more than one of the results change, named as the list names them, such as 見出し or
 * ノート: what makes proposals overlap there (K2-6).
 */
export function overlapNames(before: Deck, afters: readonly Deck[], slideId: string): string[] {
  const source = findSlide(before, slideId);
  if (!source) return [];
  const old = new Map(elementsOf(source).map((element) => [element.id, element]));
  const counts = new Map<string, number>();
  for (const after of afters) {
    const target = findSlide(after, slideId);
    if (!target) continue;
    const now = new Map(elementsOf(target).map((element) => [element.id, element]));
    const marks = changedElements(before, after, slideId);
    const parts = new Set<string>();
    for (const id of [...marks.changed, ...marks.removed]) {
      const element = old.get(id)!,
        next = now.get(id);
      // A group changes whenever an element in it does, and that element is the one that overlaps.
      if (element.type === "group" && next && sameJson(ownValues(element, false), ownValues(next, false))) continue;
      parts.add(`element:${id}`);
    }
    if ((source.notes ?? "") !== (target.notes ?? "")) parts.add("notes");
    if (slideChanges(before, after, source, target).length) parts.add("slide");
    for (const part of parts) counts.set(part, (counts.get(part) ?? 0) + 1);
  }
  const names = [...counts]
    .filter(([, n]) => n > 1)
    .map(([part]) =>
      part === "notes" ? "ノート" : part === "slide" ? "スライドの設定" : elementLabel(old.get(part.slice("element:".length))!),
    );
  return [...new Set(names)];
}

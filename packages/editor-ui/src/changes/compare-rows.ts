// What a part of a change made different in words, including what a slide does not show, such as notes, the order of the
// slides and the theme. Everything here is the difference between two documents: the one without the part and the
// current one.

import type { ChangePart, Color, Deck, Fill, FontRef, Paragraph, Slide, SlideElement, TextBody, TextStyle } from "@ptica/core/app-api";
import { masterGraphics, sameJson, slideMasterLayout, slideTheme } from "@ptica/core/engine";
import { THEME_COLOR_LABELS } from "../color-field.ts";
import { TEXT_BOX_TITLE } from "../text-box-properties.ts";
import { OPAQUE } from "../units.ts";

/**
 * One line of the list: what changed, from what, to what. A line without `from` is an addition, a removal, or a change
 * that the line names without its values, such as 書式や位置. A line with `from` stands for one value.
 */
export interface CompareRow {
  what: string;
  from?: string;
  to: string;
  /** The slide that the line speaks of. Lines about the order of the slides or the deck have none. */
  slideId?: string;
  /** The caption of that slide, where the part has several and the line does not name it itself. */
  on?: string;
}

const NONE = "（なし）";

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

/** Every element of a slide, including those inside groups. The page numbers follow the order, so they are left out. */
function elementsOf(slide: Slide): SlideElement[] {
  const out: SlideElement[] = [];
  const walk = (elements: readonly SlideElement[]) => {
    for (const element of elements) {
      out.push(withoutNumber(element));
      if (element.type === "group") walk(element.children);
    }
  };
  walk(slide.elements);
  return out;
}

function withoutNumber(element: SlideElement): SlideElement {
  if (element.type !== "shape" || !element.pageNumber || !element.text) return element;
  const paragraphs = element.text.paragraphs.map((paragraph) => ({
    ...paragraph,
    inlines: paragraph.inlines.map((inline) => (inline.type === "text" ? { ...inline, text: "" } : inline)),
  }));
  return { ...element, text: { ...element.text, paragraphs } };
}

export function findSlide(deck: Deck, slideId: string): Slide | undefined {
  return deck.slides.find((slide) => slide.id === slideId);
}

/** The number of a slide, counted from 1, or 0 when the deck does not hold it. */
function slideNumber(deck: Deck, slideId: string): number {
  return deck.slides.findIndex((slide) => slide.id === slideId) + 1;
}

/** The text of the slide's title, or of its first element with text. */
export function slideTitle(slide: Slide | undefined, limit = 24): string {
  if (!slide) return "";
  const elements = elementsOf(slide);
  const title = elements.find((element) => element.role === "title");
  return shorten(
    elementText(title ?? elements.find((element) => elementText(element)) ?? elements[0] ?? ({} as SlideElement)) || "",
    limit,
  );
}

/** How many slides the name of a part lists. */
const NAMED_SLIDES = 3;

/**
 * The name of a part on its card: its slide, or the slides and what else it changed together. The order of the slides
 * goes by that name alone where no slide changed itself, since the slides that moved are members of its part too. A
 * slide has the name that the current document gives it, or else the one it had before.
 */
export function partLabel(before: Deck, after: Deck, { members }: Pick<ChangePart, "members">, rows: readonly CompareRow[]): string {
  const ids = members.filter((member) => member.startsWith("slide:")).map((member) => member.slice("slide:".length));
  const named = members.includes("order") ? ids.filter((id) => rows.some((row) => row.slideId === id)) : ids;
  const slides = named.map((id) => {
    const deck = findSlide(after, id) ? after : before;
    const title = slideTitle(findSlide(deck, id));
    const number = slideNumber(deck, id);
    const name = !number ? "スライド" : members.length > 1 ? slideCaption(before, after, id) : `スライド${number}`;
    return title ? `${name}「${title}」` : name;
  });
  if (slides.length > NAMED_SLIDES) slides.push(`ほか${slides.splice(NAMED_SLIDES).length}枚`);
  const others = rows.filter((row) => row.slideId === undefined).map((row) => row.what);

  if (!rows.length) others.push(...(members.includes("order") ? [ORDER] : []), ...(members.includes("deck") ? ["文書全体"] : []));
  return [...slides, ...others].join(" ・ ");
}

/** The caption of a slide, such as スライド3（追加）. */
export function slideCaption(before: Deck, now: Deck, slideId: string): string {
  const number = slideNumber(now, slideId);
  if (!number) return `スライド${slideNumber(before, slideId)}（削除）`;
  return findSlide(before, slideId) ? `スライド${number}` : `スライド${number}（追加）`;
}

/** The prompts of its layout that a slide shows, in the placeholders that nobody has filled in. */
function shownPrompts(deck: Deck, slide: Slide): string[] {
  const layout = slideMasterLayout(deck, slide);
  return slide.elements.flatMap((element) => {
    if (element.type !== "shape" || !element.placeholder || plainText(element.text)) return [];
    const prompt = layout?.elements.find(({ id }) => id === element.placeholder!.sourceId);
    return prompt?.type === "shape" ? [plainText(prompt.text)] : [];
  });
}

/** The slides that a change of the theme, the masters, the layouts or the size makes look different. */
export function restyledSlides(before: Deck, after: Deck): string[] {
  const look = (deck: Deck, slide: Slide) => [
    deck.slideSize,
    slideTheme(deck, slide),
    masterGraphics(deck, slide),
    shownPrompts(deck, slide),
  ];
  const restyled = after.slides.filter((slide) => {
    const old = findSlide(before, slide.id);
    return old && !sameJson(look(before, old), look(after, slide));
  });
  return restyled.map(({ id }) => id);
}

/** The slides of a part, in the order of the current document; a deleted slide follows in the order it had. */
export function partSlides(before: Deck, after: Deck, part: Pick<ChangePart, "members">): string[] {
  const ids = part.members.filter((member) => member.startsWith("slide:")).map((member) => member.slice("slide:".length));
  const rank = (id: string) => slideNumber(after, id) || slideNumber(before, id) + after.slides.length || 0;
  return [...ids].sort((a, b) => rank(a) - rank(b));
}

/** The elements to outline on a slide of the current document: the added ones and the changed ones, those restacked included. */
export function changedElements(before: Deck, after: Deck, slideId: string): Set<string> {
  const source = findSlide(before, slideId),
    target = findSlide(after, slideId);
  const changed = new Set<string>();
  if (!target) return changed;
  const old = new Map(source ? elementsOf(source).map((element) => [element.id, element]) : []);
  for (const element of elementsOf(target)) if (!sameJson(old.get(element.id), element)) changed.add(element.id);
  if (source) for (const move of stackMoves(source, target)) changed.add(move.element.id);
  return changed;
}

/** An element that a part put in front of or behind others, with its place among them before and after. */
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
 * The values of an element that a line of its own describes: everything but its text and the elements that a group
 * holds, which have lines of their own.
 */
function ownValues(element: SlideElement): object {
  const {
    children: _children,
    text: _text,
    textSlots: _slots,
    ...own
  } = element as SlideElement & { children?: unknown; text?: unknown; textSlots?: unknown };
  if (element.type !== "table") return own;
  return { ...own, cells: element.cells.map(({ text: _cellText, ...cell }) => cell) };
}

function elementChanges(before: Deck, after: Deck, slideId: string): CompareRow[] {
  const changes: CompareRow[] = [];
  const source = findSlide(before, slideId),
    target = findSlide(after, slideId);
  const old = new Map(source ? elementsOf(source).map((element) => [element.id, element]) : []);
  const now = new Map(target ? elementsOf(target).map((element) => [element.id, element]) : []);
  for (const element of now.values()) {
    const previous = old.get(element.id);
    if (!previous) {
      changes.push({ what: `${elementLabel(element)}の追加`, to: shorten(elementText(element)) || "—" });
      continue;
    }
    if (previous === element || sameJson(previous, element)) continue;
    const label = elementLabel(element);
    const from = elementText(previous),
      to = elementText(element);
    if (from !== to) changes.push({ what: `${label}の文字`, from: shorten(from) || NONE, to: shorten(to) || NONE });
    changes.push(...textFormatChanges(label, bodiesOf(previous), bodiesOf(element), from !== to));
    changes.push(...ownChanges(label, ownValues(previous), ownValues(element)));
  }
  for (const element of old.values())
    if (!now.has(element.id)) changes.push({ what: `${elementLabel(element)}の削除`, to: shorten(elementText(element)) || "—" });
  if (source && target)
    for (const move of stackMoves(source, target))
      changes.push({
        what: `${elementLabel(move.element)}の重なり順`,
        from: stackPlace(move.from, move.of),
        to: stackPlace(move.to, move.of),
      });
  return changes;
}

/** A value that a line names, with how to write it. A value it cannot write is named without its values. */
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
  size: { name: "文字の大きさ", write: (size) => `${size / 100}pt` },
  color: { name: "文字の色", write: colorName },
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
  insets: { name: TEXT_BOX_TITLE },
  wrap: { name: TEXT_BOX_TITLE },
  vertical: { name: TEXT_BOX_TITLE },
  autofit: { name: TEXT_BOX_TITLE },
  paragraphSpacingAtEdges: { name: TEXT_BOX_TITLE },
};

/** The values the element itself has that a line names with its values. The rest is named as 書式や位置. */
const ELEMENT_NAMES: Record<string, ValueName<never>> = {
  fill: {
    name: "塗り",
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
): CompareRow[] {
  const changes: CompareRow[] = [];
  const unwritten = new Set<string>();
  for (const key of Object.keys(names) as (keyof T & string)[]) {
    // The values a side has, each once, so that only a value that differs makes a line.
    const has = (values: readonly unknown[], value: unknown) => values.some((other) => sameJson(other ?? null, value ?? null));
    const distinct = (values: readonly T[]) => {
      const found: T[typeof key][] = [];
      for (const value of values) if (!has(found, value[key])) found.push(value[key]);
      return found;
    };
    const was = distinct(from),
      now = distinct(to);
    if (was.length === now.length && was.every((value) => has(now, value))) continue;
    const { name, write } = names[key]!;
    const wrote = (values: unknown[]) =>
      values.length === 1 && values[0] !== undefined && values[0] !== null ? write?.(values[0] as never) : undefined;
    // A whole text that had several values and now has one says that it was mixed, which is what the person saw.
    const before = was.length > 1 && now.length === 1 ? "混在" : wrote(was);
    const after = wrote(now);
    if (before !== undefined && after !== undefined && before !== after)
      changes.push({ what: `${label}の${name}`, from: before, to: after });
    else unwritten.add(name);
  }
  for (const name of unwritten) changes.push({ what: `${label}の${name}`, to: "変更" });
  return changes;
}

/**
 * What changed in the format of an element's text, one value at a time: the text box, the paragraphs and the
 * characters. A difference none of those values tells, such as the format of an empty line's end, gets a line of its
 * own, so that every change has a line.
 */
function textFormatChanges(label: string, from: readonly TextBody[], to: readonly TextBody[], textChanged: boolean): CompareRow[] {
  const residual: CompareRow[] = textChanged || sameJson(from, to) ? [] : [{ what: `${label}の文字の書式`, to: "変更" }];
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
function ownChanges(label: string, from: object, to: object): CompareRow[] {
  const a = from as Record<string, unknown>,
    b = to as Record<string, unknown>;
  const keys = [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((key) => !sameJson(a[key], b[key]));
  const named = keys.filter((key) => key in ELEMENT_NAMES);
  const changes = valueChanges(label, Object.fromEntries(named.map((key) => [key, ELEMENT_NAMES[key]!])), [a], [b]);
  if (keys.length > named.length) changes.push({ what: label, to: "書式や位置" });
  return changes;
}

/** The name of a layout of the deck, as the layout menus write it. */
function layoutName(deck: Deck, id: string | undefined): string {
  return deck.masterLayouts?.find((layout) => layout.id === id)?.name ?? NONE;
}

/** The parts of a slide that the list names one by one. The rest of a slide is named as スライドの設定. */
const SLIDE_PARTS = new Set(["id", "elements", "notes", "background", "masterLayoutId", "hidden", "hideMasterGraphics"]);

/** What changed on a slide itself, as opposed to its elements and its notes. */
function slideChanges(before: Deck, after: Deck, source: Slide, target: Slide): CompareRow[] {
  const changes: CompareRow[] = [];
  if (!sameJson(source.background, target.background)) changes.push({ what: "背景", to: "変更" });
  if (source.masterLayoutId !== target.masterLayoutId)
    changes.push({
      what: "レイアウト",
      from: layoutName(before, source.masterLayoutId),
      to: layoutName(after, target.masterLayoutId),
    });
  const chosen = (on: boolean | undefined) => (on ? "する" : "しない");
  if (!!source.hidden !== !!target.hidden) changes.push({ what: "発表で飛ばす", from: chosen(source.hidden), to: chosen(target.hidden) });
  if (!!source.hideMasterGraphics !== !!target.hideMasterGraphics)
    changes.push({ what: "マスターの共通図形を隠す", from: chosen(source.hideMasterGraphics), to: chosen(target.hideMasterGraphics) });
  const rest = (slide: Slide) => Object.fromEntries(Object.entries(slide).filter(([key]) => !SLIDE_PARTS.has(key)));
  if (!sameJson(rest(source), rest(target))) changes.push({ what: "スライドの設定", to: "変更" });
  return changes;
}

/** The parts of a deck that the list names one by one. The slides have parts of their own, and assets come with them. */
const DECK_PARTS = new Set(["slides", "assets", "theme", "masters", "masterLayouts", "slideSize", "sections"]);

function deckChanges(before: Deck, after: Deck): CompareRow[] {
  const changes: CompareRow[] = [];
  // A master can have a theme of its own, which its slides take in place of the deck's.
  const themes = ({ theme, masters = [] }: Deck) => [theme, masters.flatMap((master) => (master.theme ? [[master.id, master.theme]] : []))];
  const designs = ({ masters = [], masterLayouts = [] }: Deck) => [masters.map(({ theme: _, ...master }) => master), masterLayouts];
  if (!sameJson(themes(before), themes(after))) changes.push({ what: "テーマ", to: "配色や書体の変更" });
  if (!sameJson(designs(before), designs(after))) changes.push({ what: "マスターとレイアウト", to: "変更" });
  if (!sameJson(before.slideSize, after.slideSize)) changes.push({ what: "スライドのサイズ", to: "変更" });
  // A slide that is new or gone joins or leaves a section, which its own line tells.
  const sections = (deck: Deck) =>
    (deck.sections ?? []).map((section) => ({
      ...section,
      slideIds: section.slideIds.filter((id) => findSlide(before, id) && findSlide(after, id)).sort(),
    }));
  if (!sameJson(sections(before), sections(after))) changes.push({ what: "セクション", to: "変更" });
  const rest = (deck: Deck) => Object.fromEntries(Object.entries(deck).filter(([key]) => !DECK_PARTS.has(key)));
  if (!sameJson(rest(before), rest(after))) changes.push({ what: "文書の設定", to: "変更" });
  // An image that no slide shows, which an agent registers or removes on its own.
  if (!changes.length && !sameJson(before.assets, after.assets)) changes.push({ what: "登録した画像", to: "変更" });
  return changes;
}

const ORDER = "スライドの順序";

function orderChange(before: Deck, after: Deck): CompareRow {
  const order = (deck: Deck) => deck.slides.map((slide) => slideNumber(before, slide.id) || "新").join(" → ");
  return { what: ORDER, from: order(before), to: order(after) };
}

/** What a part changed, one line each. Every change that the part made has a line. */
export function describePart(before: Deck, after: Deck, part: Pick<ChangePart, "members">): CompareRow[] {
  const changes: CompareRow[] = [];
  const several = part.members.filter((member) => member.startsWith("slide:")).length > 1;
  for (const member of part.members) {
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
    const own: CompareRow[] = source && target ? slideChanges(before, after, source, target) : [];
    own.push(...elementChanges(before, after, id));
    const fromNotes = source?.notes ?? "",
      toNotes = target?.notes ?? "";
    if (fromNotes !== toNotes) own.push({ what: "ノート", from: shorten(fromNotes) || NONE, to: shorten(toNotes) || NONE });
    if (!source && target) changes.push({ what: "スライドの追加", to: `スライド${slideNumber(after, id)}`, slideId: id });
    if (source && !target) changes.push({ what: "スライドの削除", to: `スライド${slideNumber(before, id)}`, slideId: id });
    changes.push(...own.map((row) => ({ ...row, slideId: id, ...(several ? { on: slideCaption(before, after, id) } : {}) })));
  }
  return changes;
}

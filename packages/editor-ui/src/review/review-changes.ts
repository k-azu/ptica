// The changes of a proposal in words (R3), including those a slide does not show, such as notes, the order of the
// slides and the theme. Everything here is the difference between the current document and the result, so a place that
// several revisions rewrote appears once, as it would end up.

import type { Deck, Slide, SlideElement, TextBody } from "@ptica/core/app-api";
import { sameJson } from "@ptica/core/engine";
import type { ReviewInput, ReviewUnit } from "./review-input.ts";

/**
 * One line of the list: what changed, from what, to what. A line without `from` is an addition, a removal, or a change
 * that the line names without its values, such as 書式や位置.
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

/** The text in an element. A table joins the text of its cells. */
function elementText(element: SlideElement): string {
  if (element.type === "table") return element.cells.map((cell) => plainText(cell.text)).join(" ");
  return "text" in element ? plainText(element.text) : "";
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
export const BASE_CHANGE: Record<"revised" | "partially-accepted" | "needs-rebuild", string> = {
  revised: "が改訂された",
  "partially-accepted": "の一部だけを反映した",
  "needs-rebuild": "が作り直しになった",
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

/** The name of a unit, which names the same thing in the list, in the index and in the card. */
export function unitLabel(before: Deck, after: Deck, unit: ReviewUnit): string {
  return unit.members
    .map((member) => {
      if (member === "order") return "スライドの順序";
      if (member === "deck") return "テーマ・レイアウト";
      const id = member.slice("slide:".length);
      const inAfter = findSlide(after, id);
      const slide = inAfter ?? findSlide(before, id);
      const number = inAfter ? slideNumber(after, id) : slideNumber(before, id);
      const title = slideTitle(slide);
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

/** The elements to outline in the result of a slide. */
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
  return result;
}

/**
 * The whole of a proposal that one card can show and apply on its own: one slide that stays, with at most three
 * values changed and nothing added or removed (L7, L8). A row such as 書式や位置 counts every value it stands for, so
 * that the card never applies more than it shows. Undefined when the proposal is larger than that.
 */
export function cardRows(before: Deck, after: Deck, unit: ReviewUnit): ReviewRow[] | undefined {
  const member = unit.members.length === 1 ? unit.members[0]! : "";
  if (!member.startsWith("slide:")) return undefined;
  const slideId = member.slice("slide:".length);
  if (!findSlide(before, slideId) || !findSlide(after, slideId)) return undefined;
  const marks = changedElements(before, after, slideId);
  if (marks.added.size || marks.removed.size) return undefined;
  const changes = unitChanges(before, after, unit);
  const values = changes.reduce((sum, change) => sum + change.values, 0);
  return values && values <= 3 ? changes.map(row) : undefined;
}

/**
 * The values of an element that a line of its own describes: everything but the elements a group holds, which have
 * lines of their own, and without its text when the text has a line already.
 */
function ownValues(element: SlideElement, withoutText: boolean): object {
  const { children: _children, ...own } = element as SlideElement & { children?: unknown };
  if (!withoutText) return own;
  const { text: _text, ...rest } = own as typeof own & { text?: unknown };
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
    const from = elementText(previous),
      to = elementText(element);
    // A changed text carries the formatting it was written with. Anything else that changed gets a line of its own.
    if (from !== to)
      changes.push({ what: `${elementLabel(element)}の文字`, from: shorten(from) || NONE, to: shorten(to) || NONE, values: 1 });
    const values = differingValues(ownValues(previous, from !== to), ownValues(element, from !== to));
    if (values) changes.push({ what: elementLabel(element), to: "書式や位置", values });
  }
  for (const element of old.values())
    if (!now.has(element.id)) changes.push({ what: `${elementLabel(element)}の削除`, to: shorten(elementText(element)) || "—", values: 1 });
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

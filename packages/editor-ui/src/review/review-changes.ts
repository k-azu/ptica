// The changes of a proposal in words (R3), including those a slide does not show, such as notes, the order of the
// slides and the theme. Everything here is the difference between the current document and the result, so a place that
// several revisions rewrote appears once, as it would end up.

import type { Deck, Slide, SlideElement, TextBody } from "@ptica/core/app-api";
import { sameJson } from "@ptica/core/engine";
import type { ReviewUnit } from "./review-input.ts";

/** One line of the list: what changed, from what, to what. A line without `from` is an addition or a removal. */
export interface ReviewRow {
  what: string;
  from?: string;
  to: string;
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
 * values changed and nothing added or removed (L7, L8). Undefined when the proposal is larger than that.
 */
export function cardRows(before: Deck, after: Deck, unit: ReviewUnit): ReviewRow[] | undefined {
  const member = unit.members.length === 1 ? unit.members[0]! : "";
  if (!member.startsWith("slide:")) return undefined;
  const slideId = member.slice("slide:".length);
  if (!findSlide(before, slideId) || !findSlide(after, slideId)) return undefined;
  const marks = changedElements(before, after, slideId);
  if (marks.added.size || marks.removed.size) return undefined;
  const rows = describeUnit(before, after, unit);
  return rows.length && rows.length <= 3 ? rows : undefined;
}

function elementRows(before: Deck, after: Deck, slideId: string): ReviewRow[] {
  const rows: ReviewRow[] = [];
  const source = findSlide(before, slideId),
    target = findSlide(after, slideId);
  const old = new Map(source ? elementsOf(source).map((element) => [element.id, element]) : []);
  const now = new Map(target ? elementsOf(target).map((element) => [element.id, element]) : []);
  for (const element of now.values()) {
    const previous = old.get(element.id);
    if (!previous) {
      rows.push({ what: `${elementLabel(element)}の追加`, to: shorten(elementText(element)) || "—" });
      continue;
    }
    if (previous === element || sameJson(previous, element)) continue;
    const from = elementText(previous),
      to = elementText(element);
    if (from !== to) rows.push({ what: `${elementLabel(element)}の文字`, from: shorten(from) || NONE, to: shorten(to) || NONE });
    else rows.push({ what: elementLabel(element), to: "書式や位置" });
  }
  for (const element of old.values())
    if (!now.has(element.id)) rows.push({ what: `${elementLabel(element)}の削除`, to: shorten(elementText(element)) || "—" });
  return rows;
}

function deckRows(before: Deck, after: Deck): ReviewRow[] {
  const rows: ReviewRow[] = [];
  if (!sameJson(before.theme, after.theme)) rows.push({ what: "テーマ", to: "配色や書体の変更" });
  if (!sameJson(before.masters ?? [], after.masters ?? []) || !sameJson(before.masterLayouts ?? [], after.masterLayouts ?? []))
    rows.push({ what: "レイアウト", to: "原本の変更" });
  if (!sameJson(before.slideSize, after.slideSize)) rows.push({ what: "スライドのサイズ", to: "変更" });
  if (!sameJson(before.sections ?? [], after.sections ?? [])) rows.push({ what: "セクション", to: "変更" });
  if (!rows.length) rows.push({ what: "文書の設定", to: "変更" });
  return rows;
}

function orderRow(before: Deck, after: Deck): ReviewRow {
  const order = (deck: Deck) => deck.slides.map((slide) => slideNumber(before, slide.id) || "新").join(" → ");
  return { what: "スライドの順序", from: order(before), to: order(after) };
}

/** The changes of one unit, one line each. */
export function describeUnit(before: Deck, after: Deck, unit: ReviewUnit): ReviewRow[] {
  const rows: ReviewRow[] = [];
  for (const member of unit.members) {
    if (member === "deck") {
      rows.push(...deckRows(before, after));
      continue;
    }
    if (member === "order") {
      rows.push(orderRow(before, after));
      continue;
    }
    const id = member.slice("slide:".length);
    const source = findSlide(before, id),
      target = findSlide(after, id);
    if (!source && target) rows.push({ what: "スライドの追加", to: `スライド${slideNumber(after, id)}` });
    if (source && !target) rows.push({ what: "スライドの削除", to: `スライド${slideNumber(before, id)}` });
    rows.push(...elementRows(before, after, id));
    const fromNotes = source?.notes ?? "",
      toNotes = target?.notes ?? "";
    if (fromNotes !== toNotes) rows.push({ what: "ノート", from: shorten(fromNotes) || NONE, to: shorten(toNotes) || NONE });
  }
  return rows;
}

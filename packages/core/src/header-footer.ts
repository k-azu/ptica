import { OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, HeaderFooter, ShapeElement, Slide, TextBody } from "./drawing-view.ts";
import { documentIds, uniqueId } from "./element-traits.ts";
import { createFrame, createParagraph, createTextBody, createTextBox, createTextRun } from "./factory.ts";
import { slideMasterLayout } from "./masters.ts";
import { sameJson } from "./snapshot.ts";

export type HeaderFooterKind = "footer" | "date";

/** PowerPointが自動の日付に使う既定のフィールド。 */
export const DEFAULT_DATE_FIELD = "datetime1";

/** 自動の日付の表示。datetime1と、保存時の日付（datetimeFigureOut）だけを計算でき、他の種類は保存値を使う。 */
export function dateFieldText(type: string, date: Date, lang: string): string | undefined {
  if (type !== DEFAULT_DATE_FIELD && type !== "datetimeFigureOut") return undefined;
  const y = date.getFullYear(),
    m = date.getMonth() + 1,
    d = date.getDate();
  return /^(ja|zh|ko)\b/i.test(lang) ? `${y}/${m}/${d}` : `${m}/${d}/${y}`;
}

/** スライド直下の、その種類の最初の枠。 */
export function headerFooterElement(slide: Slide, kind: HeaderFooterKind): ShapeElement | undefined {
  return slide.elements.find((el): el is ShapeElement => el.type === "shape" && el.placeholder?.kind === kind);
}

const shown = (settings: HeaderFooter | undefined, kind: HeaderFooterKind): boolean => !!settings?.[kind].enabled && !!settings[kind].text;

function slotText(body: TextBody, text: string): TextBody {
  const p = body.paragraphs[0]!;
  const style = p.inlines.find((inline) => inline.type === "text")?.style ?? p.endStyle;
  return { ...body, paragraphs: [{ ...p, inlines: [{ type: "text", text, style }] }] };
}

/** PowerPointの16:9の既定のレイアウトの位置を、スライド寸法に合わせて拡縮する。 */
function defaultFrame(deck: Deck, kind: HeaderFooterKind) {
  const sx = deck.slideSize.cx / 12192000,
    sy = deck.slideSize.cy / 6858000;
  const [x, cx] = kind === "footer" ? [4038600, 4114800] : [838200, 2743200];
  return createFrame(Math.round(x * sx), Math.round(6356350 * sy), Math.round(cx * sx), Math.round(365125 * sy));
}

function createSlot(deck: Deck, slide: Slide, kind: HeaderFooterKind, settings: HeaderFooter, ids: Set<string>): ShapeElement {
  const base = `${slide.id.slice(0, 80)}-${kind}`;
  const id = uniqueId(ids, (n) => (n ? `${base}-${n}` : base));
  const source = slideMasterLayout(deck, slide)?.elements.find(
    (el): el is ShapeElement => el.type === "shape" && el.placeholder?.kind === kind && !!el.text,
  );
  const text = settings[kind].text;
  const body = source?.text
    ? slotText(source.text, text)
    : createTextBody([createParagraph([createTextRun(text, { size: 1200 })], { align: kind === "footer" ? "center" : "left" })], {
        anchor: "middle",
      });
  return createTextBox(id, source?.frame ?? defaultFrame(deck, kind), body, {
    name: kind === "footer" ? "フッター" : "日付",
    placeholder: { kind, ...(source ? { sourceId: source.id } : {}) },
    ...(kind === "date" && settings.date.mode === "auto" ? { dateField: { type: DEFAULT_DATE_FIELD } } : {}),
  });
}

/** Whether the element is a footer or a date as the settings of the deck make it, which nobody changed since. */
export function isNewHeaderFooter(deck: Deck, slide: Slide, element: ShapeElement): boolean {
  const kind = element.placeholder?.kind;
  if ((kind !== "footer" && kind !== "date") || !shown(deck.headerFooter, kind)) return false;
  return sameJson({ ...createSlot(deck, slide, kind, deck.headerFooter!, new Set()), id: element.id }, element);
}

function insertSlot(deck: Deck, slide: Slide, kind: HeaderFooterKind, settings: HeaderFooter, ids: Set<string>): Operation {
  return {
    type: "insertElement",
    slideId: slide.id,
    parentId: null,
    index: slide.elements.length,
    element: createSlot(deck, slide, kind, settings, ids),
  };
}

/**
 * Sets the footer and the date of the whole document, and gives every slide the slots to match: a missing one is added, and
 * one that is turned off is removed. For an automatic date, the caller passes the current display that dateFieldText gives
 * as its text, since the core does not read the clock.
 */
export function setHeaderFooter(deck: Deck, settings: HeaderFooter): Operation[] {
  if (settings.footer.text.includes("\n") || settings.date.text.includes("\n"))
    throw new OperationError("invalid-header-footer", "Use a single line for footer and date text.");
  return [{ type: "setDeckProps", props: { headerFooter: settings } }, ...slotOperations(deck, settings, () => true)];
}

/** The operations that give the slots of the slides what the settings say, for the slots that `follows` picks. */
function slotOperations(
  deck: Deck,
  settings: HeaderFooter,
  follows: (slide: Slide, kind: HeaderFooterKind, slot: ShapeElement | undefined) => boolean,
): Operation[] {
  const operations: Operation[] = [];
  const ids = documentIds(deck);
  for (const slide of deck.slides)
    for (const kind of ["date", "footer"] as const) {
      const slot = headerFooterElement(slide, kind);
      if (!follows(slide, kind, slot)) continue;
      if (!shown(settings, kind)) {
        if (slot) operations.push({ type: "deleteElement", elementId: slot.id });
      } else if (!slot) operations.push(insertSlot(deck, slide, kind, settings, ids));
      else
        operations.push({
          type: "setElementProps",
          elementId: slot.id,
          props: {
            text: slotText(slot.text ?? createTextBody([]), settings[kind].text),
            ...(kind === "date" ? { dateField: settings.date.mode === "auto" ? { type: DEFAULT_DATE_FIELD } : null } : {}),
          },
        });
    }
  return operations;
}

/**
 * The operations that take the slots along when an edit written for `start` turns the settings of `current` into those of
 * `deck`. The edit does not know the slides that came after `start`, whose slots the editor made by the settings of
 * `current`. A slot with another text stays.
 */
export function followHeaderFooter(start: Deck, current: Deck, deck: Deck): Operation[] {
  const { headerFooter: from } = current;
  const known = new Set(start.slides.map((slide) => slide.id));
  const newer = new Set(current.slides.flatMap((slide) => (known.has(slide.id) ? [] : [slide.id])));
  const text = (slot: ShapeElement) =>
    slot.text?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");
  return slotOperations(
    deck,
    deck.headerFooter ?? EMPTY_HEADER_FOOTER,
    (slide, kind, slot) => newer.has(slide.id) && (slot ? shown(from, kind) && text(slot) === from![kind].text : !shown(from, kind)),
  );
}

const EMPTY_HEADER_FOOTER: HeaderFooter = { footer: { enabled: false, text: "" }, date: { enabled: false, mode: "auto", text: "" } };

/** 設定欄の入力。省いた値は現在の設定を引き継ぐ。 */
export interface HeaderFooterInput {
  footerEnabled: boolean;
  footerText?: string;
  dateEnabled: boolean;
  dateMode?: HeaderFooter["date"]["mode"];
  dateText?: string;
}

/**
 * 設定欄の入力から、文書全体のフッターと日付の設定を作る。setHeaderFooter へそのまま渡せる。
 * today は dateFieldText で求めた今日の表示（Coreは時計を読まない）。枠の保存値が空だと枠を作らないので、
 * 自動の日付にも今日の日付を入れ、固定へ切り替えた直後も同じ文字から始める。
 */
export function headerFooterSettings(current: HeaderFooter | undefined, input: HeaderFooterInput, today: string): HeaderFooter {
  const base = current ?? EMPTY_HEADER_FOOTER;
  const mode = input.dateMode ?? base.date.mode;
  const typed = input.dateText ?? base.date.text;
  return {
    footer: { enabled: input.footerEnabled, text: input.footerText ?? base.footer.text },
    date: { enabled: input.dateEnabled, mode, text: mode === "auto" ? today : typed || today },
  };
}

/** スライドごとに表示を切り替えられる種類。文書で有効にし、文字がある種類だけ。 */
export function slideHeaderFooterKinds(deck: Deck): HeaderFooterKind[] {
  return (["footer", "date"] as const).filter((kind) => shown(deck.headerFooter, kind));
}

/** このスライドだけ枠を足す・消す。文書全体の設定は変えない。 */
export function setSlideHeaderFooter(deck: Deck, slideId: string, kind: HeaderFooterKind, visible: boolean): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "Slide not found.");
  const slot = headerFooterElement(slide, kind);
  if (!visible) return slot ? [{ type: "deleteElement", elementId: slot.id }] : [];
  if (slot) return [];
  if (!deck.headerFooter || !shown(deck.headerFooter, kind)) throw new OperationError("not-found", "Set the deck footer text.");
  return [insertSlot(deck, slide, kind, deck.headerFooter, documentIds(deck))];
}

/** 文書の設定が有効なら、新しいスライドに枠を足す。消した枠は通常の編集では復活させない。 */
export function headerFooterOperations(before: Deck, after: Deck): Operation[] {
  const settings = after.headerFooter;
  if (!settings || (!shown(settings, "footer") && !shown(settings, "date"))) return [];
  const previous = new Set(before.slides.map((s) => s.id));
  const operations: Operation[] = [];
  let ids: Set<string> | undefined;
  for (const slide of after.slides) {
    if (previous.has(slide.id)) continue;
    for (const kind of ["date", "footer"] as const)
      if (shown(settings, kind) && !headerFooterElement(slide, kind)) {
        ids ??= documentIds(after);
        operations.push(insertSlot(after, slide, kind, settings, ids));
      }
  }
  return operations;
}

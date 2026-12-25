// Which kinds show and how the settings go together is in the core (headerFooterSettings and slideHeaderFooterKinds).
import {
  DEFAULT_DATE_FIELD,
  type Deck,
  dateFieldText,
  type HeaderFooter,
  type HeaderFooterKind,
  headerFooterElement,
  headerFooterSettings,
  setHeaderFooter,
  setSlideHeaderFooter,
  slideHeaderFooterKinds,
} from "@ptica/core/engine";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

const EMPTY: HeaderFooter = { footer: { enabled: false, text: "" }, date: { enabled: false, mode: "auto", text: "" } };
const NAMES: Record<HeaderFooterKind, string> = { footer: "フッター", date: "日付" };

/** The footer and the date of the whole document, which every slide with a place for them gets. */
export function documentHeaderFooterFields(parent: HTMLElement, deck: Deck, apply: ApplyEdit, now: () => Date = () => new Date()): void {
  const { footer, date } = deck.headerFooter ?? EMPTY;
  const fields = new PropertyFields(parent);
  fields.check("footerEnabled", "フッターを表示", footer.enabled, { caption: NAMES.footer });
  const text = (key: string, label: string, value: string, maxLength: number) =>
    Object.assign(fields.input(key, label, value, "text", { caption: "" }), { maxLength, placeholder: label });
  if (footer.enabled) text("footerText", "フッターの文字", footer.text, 1024);
  fields.check("dateEnabled", "日付を表示", date.enabled, { caption: NAMES.date });
  if (date.enabled) {
    fields.select(
      "dateMode",
      "日付の種類",
      [
        ["auto", "今日の日付"],
        ["fixed", "決めた文字"],
      ],
      date.mode,
      { caption: "" },
    );
    if (date.mode === "fixed") text("dateText", "日付の文字", date.text, 256);
  }
  fields.onChange(() =>
    apply((deck) => {
      const own = deck.headerFooter ?? EMPTY;
      const changed = (key: string) => fields.dirty.has(key);
      return setHeaderFooter(
        deck,
        headerFooterSettings(
          deck.headerFooter,
          {
            footerEnabled: changed("footerEnabled") ? fields.checked("footerEnabled") : own.footer.enabled,
            dateEnabled: changed("dateEnabled") ? fields.checked("dateEnabled") : own.date.enabled,
            ...(changed("footerText") && { footerText: fields.value("footerText") }),
            ...(changed("dateMode") && { dateMode: fields.value("dateMode") as HeaderFooter["date"]["mode"] }),
            ...(changed("dateText") && { dateText: fields.value("dateText") }),
          },
          dateFieldText(DEFAULT_DATE_FIELD, now(), "ja-JP")!,
        ),
      );
    }, "フッターと日付の設定"),
  );
}
export const headerFooterSummary = ({ headerFooter = EMPTY }: Deck): string =>
  (["footer", "date"] as const)
    .filter((kind) => headerFooter[kind].enabled)
    .map((kind) => NAMES[kind])
    .join("・") || "なし";

/** Whether a slide shows the footer and the date, of the kinds that the document uses. */
export function slideHeaderFooterFields(parent: HTMLElement, deck: Deck, slideId: string, apply: ApplyEdit): void {
  const slide = deck.slides.find((s) => s.id === slideId);
  const kinds = slideHeaderFooterKinds(deck);
  if (!slide || !kinds.length) return;
  const fields = new PropertyFields(parent);
  for (const kind of kinds) fields.check(kind, NAMES[kind], !!headerFooterElement(slide, kind));
  fields.onChange(() =>
    apply(
      (deck) =>
        kinds.filter((kind) => fields.dirty.has(kind)).flatMap((kind) => setSlideHeaderFooter(deck, slideId, kind, fields.checked(kind))),
      "フッターと日付の表示",
    ),
  );
}

// 参考実装の書式パネルの欄。表示する種類と設定の組み立ては Core（headerFooterSettings・slideHeaderFooterKinds）にある。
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

/** 文書全体のフッターと日付。全スライドの枠へ適用する。 */
export function documentHeaderFooterFields(
  parent: HTMLElement,
  deck: Deck,
  apply: ApplyEdit,
  now: () => Date = () => new Date(),
): HTMLElement {
  const current = deck.headerFooter ?? EMPTY;
  const fields = new PropertyFields(parent, "フッターと日付");
  fields.parent.dataset.section = "header-footer";
  fields.input("footerEnabled", "フッターを表示", current.footer.enabled, "checkbox").closest("label")!.classList.add("pg-field-wide");
  if (current.footer.enabled) fields.input("footerText", "フッターの文字", current.footer.text, "text").maxLength = 1024;
  fields.input("dateEnabled", "日付を表示", current.date.enabled, "checkbox").closest("label")!.classList.add("pg-field-wide");
  if (current.date.enabled) {
    fields.select(
      "dateMode",
      "日付の種類",
      [
        ["auto", "自動で更新"],
        ["fixed", "固定"],
      ],
      current.date.mode,
    );
    if (current.date.mode === "fixed") fields.input("dateText", "日付の文字", current.date.text, "text").maxLength = 256;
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
  return fields.parent;
}

/** このスライドの枠の表示。文書で使っている種類だけ欄を出す。 */
export function slideHeaderFooterFields(parent: HTMLElement, deck: Deck, slideId: string, apply: ApplyEdit): HTMLElement | undefined {
  const slide = deck.slides.find((s) => s.id === slideId);
  const kinds = slideHeaderFooterKinds(deck);
  if (!slide || !kinds.length) return undefined;
  const fields = new PropertyFields(parent, "フッターと日付");
  fields.parent.dataset.section = "slide-header-footer";
  const labels: Record<HeaderFooterKind, string> = { footer: "このスライドにフッターを表示", date: "このスライドに日付を表示" };
  for (const kind of kinds)
    fields.input(kind, labels[kind], !!headerFooterElement(slide, kind), "checkbox").closest("label")!.classList.add("pg-field-wide");
  fields.onChange(() =>
    apply(
      (deck) =>
        kinds.filter((kind) => fields.dirty.has(kind)).flatMap((kind) => setSlideHeaderFooter(deck, slideId, kind, fields.checked(kind))),
      "フッターと日付の表示",
    ),
  );
  return fields.parent;
}

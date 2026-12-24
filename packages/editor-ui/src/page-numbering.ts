import { type Deck, pageNumberElement, setPageNumbering, setSlideNumberVisibility } from "@ptica/core/engine";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

export function showsPageNumber(deck: Deck, index: number): boolean {
  const slide = deck.slides[index];
  return !!slide && !!deck.pageNumbering?.enabled && !!pageNumberElement(slide)?.pageNumber?.visible;
}

/** The page numbers of the whole document, and the numbers that the first slides get. */
export function documentPageNumberingFields(parent: HTMLElement, deck: Deck, apply: ApplyEdit): void {
  const enabled = !!deck.pageNumbering?.enabled,
    start = deck.pageNumbering?.start ?? 1;
  const fields = new PropertyFields(parent);
  fields.check("enabled", "ページ番号を付ける", enabled);
  if (enabled) {
    fields.number("start", "1枚目の番号", start, { min: 0, max: 9999, whole: true });
    const example = parent.ownerDocument.createElement("p");
    example.className = "pg-field-status";
    example.textContent = `${deck.slides
      .slice(0, 4)
      .map((_, i) => `${i + 1}枚目: ${showsPageNumber(deck, i) ? start + i : "なし"}`)
      .join(" / ")}${deck.slides.length > 4 ? " …" : ""}`;
    fields.append(example);
  }
  const coverHidden = enabled && start === 0 && deck.slides.length > 0 && !showsPageNumber(deck, 0);
  if (!coverHidden && deck.slides.length)
    fields.link("表紙の番号を隠し、2枚目を1にする", () =>
      apply((deck) => setPageNumbering(deck, { enabled: true, start: 0, hideFirst: true }), "ページ番号の設定"),
    );
  fields.onChange(() =>
    apply((deck) => {
      const enabled = fields.dirty.has("enabled") ? fields.checked("enabled") : !!deck.pageNumbering?.enabled;
      return setPageNumbering(deck, { enabled, ...(fields.dirty.has("start") && enabled && { start: fields.stored("start") }) });
    }, "ページ番号の設定"),
  );
}

/** Whether a slide shows its number. Without numbers in the document, only the way to turn them on. */
export function slidePageNumberFields(parent: HTMLElement, deck: Deck, slideId: string, apply: ApplyEdit, openDocument: () => void): void {
  const index = deck.slides.findIndex((s) => s.id === slideId);
  if (index < 0) return;
  const fields = new PropertyFields(parent);
  if (!deck.pageNumbering?.enabled) {
    fields.link("ページ番号を設定", openDocument);
    return;
  }
  const number = (deck.pageNumbering.start ?? 1) + index;
  const shown = showsPageNumber(deck, index);
  const check = fields.check("visible", "ページ番号", shown);
  check.closest("label")!.title = shown ? `番号: ${number}` : `番号は出ません（${number}番として数えます）`;
  fields.onChange(() => apply((deck) => setSlideNumberVisibility(deck, slideId, fields.checked("visible")), "ページ番号の設定"));
}

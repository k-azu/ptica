import { type Deck, pageNumberElement, setPageNumbering, setSlideNumberVisibility } from "@ptica/core/engine";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

function shown(deck: Deck, index: number): boolean {
  const slide = deck.slides[index];
  return !!slide && !!deck.pageNumbering?.enabled && !!pageNumberElement(slide)?.pageNumber?.visible;
}

/**
 * 文書全体のページ番号。表示の有無・1枚目の番号と、先頭の数枚に付く番号を示す。
 * スライドごとの表示は slidePageNumberFields で、スライドの範囲に置く。
 */
export function documentPageNumberingFields(parent: HTMLElement, deck: Deck, apply: ApplyEdit): HTMLElement {
  const doc = parent.ownerDocument;
  const numbering = deck.pageNumbering;
  const enabled = !!numbering?.enabled,
    start = numbering?.start ?? 1;
  const whole = new PropertyFields(parent, "ページ番号");
  whole.parent.dataset.section = "page-numbering";
  whole.input("enabled", "ページ番号を表示", enabled, "checkbox").closest("label")!.classList.add("pg-field-wide");
  if (enabled) {
    const first = whole.input("start", "1枚目の番号", start, "number");
    first.min = "0";
    first.max = "9999";
    first.step = "1";
    const example = doc.createElement("p");
    example.className = "pg-field-status";
    example.textContent = `${deck.slides
      .slice(0, 4)
      .map((_, i) => `${i + 1}枚目: ${shown(deck, i) ? start + i : "なし"}`)
      .join(" / ")}${deck.slides.length > 4 ? " …" : ""}`;
    whole.parent.append(example);
  }
  const coverHidden = enabled && start === 0 && deck.slides.length > 0 && !shown(deck, 0);
  whole.button(coverHidden ? "表紙の番号を隠し、2枚目を1にする（設定済み）" : "表紙の番号を隠し、2枚目を1にする", () =>
    apply((deck) => setPageNumbering(deck, { enabled: true, start: 0, hideFirst: true }), "ページ番号の設定"),
  );
  const preset = whole.parent.lastElementChild as HTMLButtonElement;
  preset.disabled = coverHidden || deck.slides.length === 0;
  whole.onChange(() =>
    apply((deck) => {
      const enabled = whole.dirty.has("enabled") ? whole.checked("enabled") : !!deck.pageNumbering?.enabled;
      return setPageNumbering(deck, { enabled, ...(whole.dirty.has("start") && enabled && { start: whole.number("start") }) });
    }, "ページ番号の設定"),
  );
  return whole.parent;
}

/**
 * このスライドの番号の表示。文書で番号を使っていないときは欄を出さず、文書の設定へ移るボタンだけを置く。
 */
export function slidePageNumberFields(
  parent: HTMLElement,
  deck: Deck,
  slideId: string,
  apply: ApplyEdit,
  openDocument: () => void,
): HTMLElement | undefined {
  const index = deck.slides.findIndex((s) => s.id === slideId);
  if (index < 0) return;
  const doc = parent.ownerDocument;
  const current = new PropertyFields(parent, "ページ番号");
  current.parent.dataset.section = "slide-page-number";
  if (!deck.pageNumbering?.enabled) {
    current.button("ページ番号を設定", openDocument);
    return current.parent;
  }
  const start = deck.pageNumbering.start ?? 1;
  current.input("visible", "このスライドに番号を表示", shown(deck, index), "checkbox").closest("label")!.classList.add("pg-field-wide");
  const note = doc.createElement("p");
  note.className = "pg-field-status";
  note.textContent = shown(deck, index) ? `番号: ${start + index}` : `番号は出ません（${start + index}番として数えます）`;
  current.parent.append(note);
  current.onChange(() => apply((deck) => setSlideNumberVisibility(deck, slideId, current.checked("visible")), "ページ番号の設定"));
  return current.parent;
}

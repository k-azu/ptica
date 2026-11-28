/** 無効化中の表示設定も往復できるように、標準の非表示属性に加えて保存する。 */
export const PAGE_NUMBER_NS = "https://cupptx.dev/ooxml/page-numbering/1";
export const PAGE_NUMBER_EXT = "{8B132304-6E05-4A1D-96BD-33AB6C71616B}";

/** ZIP内の順序と図形番号から決定的かつ文書内で一意なGUIDを作る。 */
export function pageNumberFieldId(slideIndex: number, drawingId: number): string {
  return `{43555050-5458-4000-8000-${slideIndex.toString(16).padStart(6, "0")}${drawingId.toString(16).padStart(6, "0")}}`.toUpperCase();
}

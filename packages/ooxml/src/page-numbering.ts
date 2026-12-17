/** Keep disabled page-numbering settings round-trippable alongside the standard hidden flag. */
export const PAGE_NUMBER_NS = "urn:ptica:ooxml:page-numbering:1";
export const PAGE_NUMBER_EXT = "{8B132304-6E05-4A1D-96BD-33AB6C71616B}";

export type GuidScope = "slide" | "master" | "layout" | "section" | "drawing";

const GUID_SCOPE_GROUP: Record<GuidScope, string> = {
  slide: "8000",
  master: "8001",
  layout: "8002",
  section: "8003",
  drawing: "8004",
};

function uint24Hex(value: number): string {
  const n = Number.isInteger(value) && value >= 0 ? value : 0;
  return (n >>> 0).toString(16).slice(-6).padStart(6, "0");
}

/** Deterministic, document-unique RFC 4122-shaped GUID scoped by part kind, part index, and item ID. */
export function scopedGuid(scope: GuidScope, partIndex: number, itemId: number): string {
  return `{43555050-5458-4000-${GUID_SCOPE_GROUP[scope]}-${uint24Hex(partIndex)}${uint24Hex(itemId)}}`.toUpperCase();
}

/** Deterministic slide field GUID derived from slide index and drawing ID. */
export function pageNumberFieldId(slideIndex: number, drawingId: number): string {
  return scopedGuid("slide", slideIndex, drawingId);
}

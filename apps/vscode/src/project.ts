import { resolveOfficeDocument, storeOfficeDocument } from "@ptica/extension-office/document";
import { type Deck, migrateDeck } from "@ptica/extension-office/model";

export function decodeProject(text: string): Deck {
  const input: unknown = JSON.parse(text);
  if (
    !input ||
    typeof input !== "object" ||
    !("format" in input) ||
    input.format !== "cupptx-project" ||
    !("version" in input) ||
    input.version !== 1 ||
    !("deck" in input)
  )
    throw new Error("Expected a cupptx-project version 1 document.");
  return resolveOfficeDocument(migrateDeck(input.deck));
}
export function encodeProject(deck: Deck, images: Record<string, string> = {}): string {
  return `${JSON.stringify({ format: "cupptx-project", version: 1, deck: storeOfficeDocument(deck), ...(Object.keys(images).length ? { images } : {}) }, null, 2)}\n`;
}

/** 新規画像は内容のハッシュで共有する。旧文書のassetIdによる参照も読み続ける。 */
export function projectImages(text: string): Record<string, string> {
  const images: unknown = JSON.parse(text).images;
  if (images === undefined) return Object.create(null);
  if (
    !images ||
    typeof images !== "object" ||
    Array.isArray(images) ||
    Object.values(images).some((p) => typeof p !== "string" || !/^assets\/[a-f0-9]{64}\.bin$/.test(p))
  )
    throw new Error("Invalid image file reference.");
  return Object.assign(Object.create(null), images) as Record<string, string>;
}
export function assetFile(id: string): string {
  return `assets/${encodeURIComponent(id)}.bin`;
}

/** JSON全体を置換せず、変わった連続区間だけをVSCodeへ送る。UTF-16のサロゲート対は分断しない。 */
export function projectTextChange(before: string, after: string): { offset: number; length: number; text: string } | undefined {
  if (before === after) return;
  let start = 0;
  const min = Math.min(before.length, after.length);
  while (start < min && before[start] === after[start]) start++;
  if (start > 0 && /[\uD800-\uDBFF]/u.test(before[start - 1]!)) start--;
  let end = 0;
  while (end < min - start && before[before.length - end - 1] === after[after.length - end - 1]) end++;
  if (end > 0 && /[\uDC00-\uDFFF]/u.test(before[before.length - end]!)) end--;
  return { offset: start, length: before.length - end - start, text: after.slice(start, after.length - end) };
}

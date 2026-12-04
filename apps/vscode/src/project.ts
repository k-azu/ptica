import { resolveOfficeDocument, storeOfficeDocument } from "@ptica/extension-office/document";
import { type Deck, migrateDeck } from "@ptica/extension-office/model";

export function decodeProject(text: string): Deck {
  return projectDeck(JSON.parse(text));
}
/** The document and the files of its images, from one reading of the text of a .ptica.json file. */
export function decodeProjectFile(text: string): { deck: Deck; images: Record<string, string> } {
  const input: unknown = JSON.parse(text);
  return { deck: projectDeck(input), images: imagePaths(input) };
}
function projectDeck(input: unknown): Deck {
  if (
    !input ||
    typeof input !== "object" ||
    !("format" in input) ||
    input.format !== "ptica-project" ||
    !("version" in input) ||
    input.version !== 1 ||
    !("deck" in input)
  )
    throw new Error("Expected a ptica-project version 1 document.");
  return resolveOfficeDocument(migrateDeck(input.deck));
}
export function encodeProject(deck: Deck, images: Record<string, string> = {}): string {
  return `${JSON.stringify({ format: "ptica-project", version: 1, deck: storeOfficeDocument(deck), ...(Object.keys(images).length ? { images } : {}) }, null, 2)}\n`;
}

/** New images share a file named by the hash of their content. References of older documents by asset ID still load. */
export function projectImages(text: string): Record<string, string> {
  return imagePaths(JSON.parse(text));
}
function imagePaths(input: unknown): Record<string, string> {
  const images: unknown = input && typeof input === "object" && "images" in input ? input.images : undefined;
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

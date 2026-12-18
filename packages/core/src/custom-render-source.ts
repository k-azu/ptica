import { locateElement } from "./apply.ts";
import { elementAssetIds } from "./asset-references.ts";
import type { CustomElement, Deck } from "./drawing-view.ts";
import { isSnapshot } from "./snapshot.ts";

// Stands for the element data while the rest of the source is written. JSON text escapes control characters, so the
// mark cannot appear anywhere else in the source.
const dataMark = {};
const DATA_MARK = "\u0000";

function canonical(value: unknown): string {
  if (value === dataMark) return DATA_MARK;
  if (Array.isArray(value)) return `[${value.map(canonical).join(",")}]`;
  if (value && typeof value === "object")
    return `{${Object.entries(value)
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
      .map(([k, v]) => `${JSON.stringify(k)}:${canonical(v)}`)
      .join(",")}}`;
  return JSON.stringify(value) ?? "null";
}

const HASH_START: readonly number[] = [2166136261, 2246822507, 3266489909, 668265263];

function hashText(hashes: number[], text: string): void {
  for (let i = 0; i < text.length; i++)
    for (let j = 0; j < hashes.length; j++) hashes[j] = Math.imul(hashes[j]! ^ text.charCodeAt(i), 16777619 + j * 2) >>> 0;
}

/**
 * The hash state after the data of a frozen element, for each source text before the data. Moving or resizing an
 * element keeps its data object, so the data, which can be a large data set, is written and hashed once. Only the data
 * of snapshot elements is recorded, because it cannot change. Elements that share data can refer to other assets, so
 * the text before the data differs between them; a few texts are kept for each data object.
 */
const dataHashes = new WeakMap<object, Map<string, readonly number[]>>();
const TEXTS_PER_DATA = 8;

/**
 * Names what the static image of a custom element depends on: what its renderer reads, apart from its position and
 * rotation. It tells two states apart and is not a signature.
 */
export function customRenderSource(element: CustomElement, deck: Deck, renderer: string): string {
  const assets = Object.entries(element.references.assets).map(([key, id]) => [key, deck.assets.find((asset) => asset.id === id)]);
  const elements = Object.entries(element.references.elements).map(([key, id]) => [key, locateElement(deck, id)?.element ?? null]);
  const source = canonical({
    extension: element.extension,
    version: element.dataVersion,
    data: dataMark,
    ...(element.textSlots
      ? {
          textSlots: element.textSlots,
          textAssets: elementAssetIds({ ...element, references: { assets: {}, elements: {} } }).map((id) =>
            deck.assets.find((asset) => asset.id === id),
          ),
        }
      : {}),
    width: element.frame.cx,
    height: element.frame.cy,
    theme: deck.theme,
    assets,
    elements,
    renderer,
  });
  // The hash is that of the whole source with the data written in place of the mark.
  const at = source.indexOf(DATA_MARK);
  const prefix = source.slice(0, at);
  const data = element.data;
  const frozen = data !== null && typeof data === "object" && (isSnapshot(element) || dataHashes.has(data)) ? data : undefined;
  const cached = frozen && dataHashes.get(frozen)?.get(prefix);
  let hashes: number[];
  if (cached) hashes = [...cached];
  else {
    hashes = [...HASH_START];
    hashText(hashes, prefix);
    hashText(hashes, canonical(data));
    if (frozen) {
      const texts = dataHashes.get(frozen) ?? new Map<string, readonly number[]>();
      dataHashes.set(frozen, texts);
      if (texts.size >= TEXTS_PER_DATA) texts.delete(texts.keys().next().value!);
      texts.set(prefix, [...hashes]);
    }
  }
  hashText(hashes, source.slice(at + DATA_MARK.length));
  return hashes.map((hash) => hash.toString(16).padStart(8, "0")).join("");
}

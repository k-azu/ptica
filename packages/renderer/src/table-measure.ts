import type { Deck, TableElement, TextBody } from "@ptica/core/app-api";
import { isVerticalText, minimumTextHeight } from "@ptica/core/engine";
import type { FontMetricsProvider } from "./metrics.ts";
import { createUnits } from "./style.ts";
import { renderTextBody } from "./text.ts";
import { measureTextBody } from "./text-measure.ts";

interface Measurement {
  theme: Deck["theme"];
  assets: Deck["assets"];
  metrics: FontMetricsProvider | undefined;
  height: number;
  strictFirstAndLastChars: boolean;
}
const immutable = new WeakSet<object>();
function isDeeplyFrozen(value: unknown): boolean {
  if (!value || typeof value !== "object") return true;
  if (immutable.has(value)) return true;
  if (!Object.isFrozen(value) || !Object.values(value).every(isDeeplyFrozen)) return false;
  immutable.add(value);
  return true;
}
const caches = new WeakMap<Document, { cells: WeakMap<TextBody, Map<number, Measurement>> }>();
function cacheFor(doc: Document) {
  let cache = caches.get(doc);
  if (!cache) {
    cache = { cells: new WeakMap() };
    caches.set(doc, cache);
    const state = cache;
    doc.fonts?.addEventListener("loadingdone", () => {
      state.cells = new WeakMap();
    });
    doc.fonts?.addEventListener("loadingerror", () => {
      state.cells = new WeakMap();
    });
  }
  return cache;
}

/** DOMの書込と高さの読取をバッチ内で分離する。凍結済み本文だけを差分計測に利用する。 */
export function measureTableCellHeights(
  deck: Deck,
  table: TableElement,
  options: { document?: Document; fontMetrics?: FontMetricsProvider; batchSize?: number; cache?: boolean } = {},
): Record<string, number> {
  const doc = options.document ?? document;
  const batchSize = options.batchSize ?? 128;
  if (!Number.isSafeInteger(batchSize) || batchSize < 1 || batchSize > 10000)
    throw new Error("The measurement batch size must be an integer from 1 to 10000.");
  const scale = 1 / 9525;
  const cache = cacheFor(doc);
  const cacheable = options.cache !== false && isDeeplyFrozen(deck.theme) && isDeeplyFrozen(deck.assets) && doc.fonts?.status !== "loading";
  const host = doc.createElement("div");
  Object.assign(host.style, { position: "absolute", visibility: "hidden", pointerEvents: "none", left: "-100000px", top: "0" });
  const heights: Record<string, number> = {};
  const positions = [0];
  for (const column of table.columns) positions.push(positions.at(-1)! + column.width);
  const pending: { cell: TableElement["cells"][number]; width: number }[] = [];
  for (const cell of table.cells) {
    const width = positions[cell.column + cell.columnSpan]! - positions[cell.column]!;
    const old = cacheable && isDeeplyFrozen(cell.text) ? cache.cells.get(cell.text)?.get(width) : undefined;
    if (
      old &&
      old.theme === deck.theme &&
      old.assets === deck.assets &&
      old.metrics === options.fontMetrics &&
      old.strictFirstAndLastChars === (deck.strictFirstAndLastChars ?? true)
    )
      heights[cell.id] = old.height;
    else pending.push({ cell, width });
  }
  if (!pending.length) return heights;
  doc.body.append(host);
  try {
    for (let start = 0; start < pending.length; start += batchSize) {
      const batch = pending.slice(start, start + batchSize).map(({ cell, width }) => {
        if (isVerticalText(cell.text)) {
          heights[cell.id] = minimumTextHeight(cell.text, width, (body, inline) => measureTextBody(deck, body, inline, options));
          return { cell, width, box: null };
        }
        const box = renderTextBody(
          cell.text,
          {
            doc,
            units: createUnits(scale),
            theme: deck.theme,
            strictFirstAndLastChars: deck.strictFirstAndLastChars ?? true,
            bulletImage: (id) => {
              const asset = deck.assets.find((asset) => asset.id === id);
              return asset ? { url: "", ratio: asset.pixelWidth / asset.pixelHeight } : undefined;
            },
            ...(options.fontMetrics ? { fontMetrics: options.fontMetrics } : {}),
          },
          width * scale,
        );
        Object.assign(box.style, {
          position: "relative",
          inset: "auto",
          width: `${width * scale}px`,
          height: "auto",
          justifyContent: "flex-start",
        });
        return { cell, width, box };
      });
      host.replaceChildren(...batch.flatMap(({ box }) => (box ? [box] : [])));
      // この区間でDOMを書き換えない。段落の内部計測はrenderTextBodyの契約を維持する。
      for (const { cell, width, box } of batch) {
        const height = box ? Math.max(1, Math.ceil(box.getBoundingClientRect().height / scale)) : heights[cell.id]!;
        heights[cell.id] = height;
        if (cacheable && isDeeplyFrozen(cell.text)) {
          let sizes = cache.cells.get(cell.text);
          if (!sizes) {
            sizes = new Map();
            cache.cells.set(cell.text, sizes);
          }
          if (sizes.size >= 8) sizes.clear();
          sizes.set(width, {
            height,
            theme: deck.theme,
            strictFirstAndLastChars: deck.strictFirstAndLastChars ?? true,
            assets: deck.assets,
            metrics: options.fontMetrics,
          });
        }
      }
    }
  } finally {
    host.remove();
  }
  return heights;
}

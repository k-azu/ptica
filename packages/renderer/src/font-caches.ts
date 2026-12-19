// What the renderer measured with the fonts of a Document. A web font that loads after a slide was drawn makes the
// values measured with the fallback font wrong, so one listener for each Document drops them all at once and then tells
// the views that drew with them.
import type { Deck, TextBody } from "@ptica/core/app-api";
import type { FontMetrics, FontMetricsProvider } from "./metrics.ts";

/** A table cell height measured for one width, with the conditions it was measured under. */
export interface CellMeasurement {
  theme: Deck["theme"];
  assets: Deck["assets"];
  metrics: FontMetricsProvider | undefined;
  height: number;
  strictFirstAndLastChars: boolean;
}

export interface FontCaches {
  /** The ascent, descent and line gap the browser reports, by font family. */
  readonly metrics: Map<string, FontMetrics | null>;
  /** Where the browser puts the baseline, by paragraph conditions. */
  readonly baselines: Map<string, number | null>;
  /** Character advances, by CSS font, kerning and text. */
  readonly widths: Map<string, number | null>;
  /** Upright advances in vertical text, by CSS font and text. */
  readonly vertical: Map<string, number>;
  /** Table cell heights, by frozen text body and then by width. */
  readonly cells: WeakMap<TextBody, Map<number, CellMeasurement>>;
}

const caches = new WeakMap<Document, FontCaches>();
const listeners = new WeakMap<Document, Set<() => void>>();

function watch(doc: Document): Set<() => void> {
  let set = listeners.get(doc);
  if (!set) {
    const subscribed = new Set<() => void>();
    set = subscribed;
    listeners.set(doc, subscribed);
    const changed = () => {
      caches.delete(doc);
      for (const listener of [...subscribed]) listener();
    };
    doc.fonts?.addEventListener("loadingdone", changed);
    doc.fonts?.addEventListener("loadingerror", changed);
  }
  return set;
}

/** The measurements made in doc since its fonts last changed. */
export function fontCaches(doc: Document): FontCaches {
  let value = caches.get(doc);
  if (!value) {
    watch(doc);
    value = { metrics: new Map(), baselines: new Map(), widths: new Map(), vertical: new Map(), cells: new WeakMap() };
    caches.set(doc, value);
  }
  return value;
}

/**
 * Calls listener each time a font of doc finishes loading or fails to, after the renderer dropped what it measured
 * before. A view that drew text then draws it again. Returns the function that stops the calls.
 */
export function onFontsChange(doc: Document, listener: () => void): () => void {
  const set = watch(doc);
  set.add(listener);
  return () => {
    set.delete(listener);
  };
}

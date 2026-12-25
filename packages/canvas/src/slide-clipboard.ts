import { OperationError } from "@ptica/core/app-api";
import {
  applyOperation,
  createEmptyDeck,
  type Deck,
  duplicateSlide,
  linkCopies,
  type Operation,
  sameJson,
  surfaceAssetIds,
} from "@ptica/core/engine";
import { basicDocumentCodec } from "./document-codec.ts";
import { Refusal } from "./failure.ts";
import { planSlideImport } from "./slide-import-plan.ts";

export const SLIDE_CLIPBOARD = "application/x-ptica-slides";
export const SLIDE_CLIPBOARD_PREFIX = "ptica-slides:";
const MAX_BYTES = 100 * 1024 * 1024;

export function encodeSlides(deck: Deck, ids: string[], images: Record<string, Uint8Array>, codec = basicDocumentCodec): string {
  const selected = new Set(ids);
  const slides = deck.slides.filter((s) => selected.has(s.id));
  if (!slides.length || slides.length !== selected.size) throw new Refusal("select-slides", "Select the slides to copy.");
  const layouts = (deck.masterLayouts ?? []).filter((l) => slides.some((s) => s.masterLayoutId === l.id));
  const masters = (deck.masters ?? []).filter((m) => layouts.some((l) => l.masterId === m.id));
  const assets = new Set([...slides, ...layouts, ...masters].flatMap((s) => surfaceAssetIds(s)));
  const snapshot: Deck = {
    ...createEmptyDeck(),
    slideSize: deck.slideSize,
    theme: deck.theme,
    ...(deck.strictFirstAndLastChars !== undefined ? { strictFirstAndLastChars: deck.strictFirstAndLastChars } : {}),
    masters,
    masterLayouts: layouts,
    assets: deck.assets.filter((a) => assets.has(a.id)),
    slides,
  };
  const data = codec.saveDocument(snapshot, images, { maxBytes: MAX_BYTES });
  let raw = "";
  for (let i = 0; i < data.length; i += 4096) raw += String.fromCharCode(...data.subarray(i, i + 4096));
  return SLIDE_CLIPBOARD_PREFIX + btoa(raw);
}

/** The slides of the clipboard for a place in the document. Links to slides of the document they are from go with `foreign`. */
export function decodeSlides(
  deck: Deck,
  images: Record<string, Uint8Array>,
  text: string,
  index: number,
  codec = basicDocumentCodec,
  foreign = false,
) {
  if (!text.startsWith(SLIDE_CLIPBOARD_PREFIX) || text.length > Math.ceil(MAX_BYTES / 3) * 4 + SLIDE_CLIPBOARD_PREFIX.length)
    throw new OperationError("unsupported-format", "The clipboard does not contain Ptica slides.");
  const source = codec.loadDocument(
    Uint8Array.from(atob(text.slice(SLIDE_CLIPBOARD_PREFIX.length)), (c) => c.charCodeAt(0)),
    MAX_BYTES,
  );
  if (!source.deck.slides.length) throw new Refusal("no-slides-to-paste", "The clipboard holds no slides.");
  if (deck.slideSize.cx !== source.deck.slideSize.cx || deck.slideSize.cy !== source.deck.slideSize.cy)
    throw new Refusal("slide-size-differs", "The copied slides have another slide size.");
  const compatible =
    sameJson(deck.theme, source.deck.theme) &&
    deck.strictFirstAndLastChars === source.deck.strictFirstAndLastChars &&
    source.deck.masters?.every((m) =>
      sameJson(
        m,
        deck.masters?.find((v) => v.id === m.id),
      ),
    ) &&
    source.deck.masterLayouts?.every((l) =>
      sameJson(
        l,
        deck.masterLayouts?.find((v) => v.id === l.id),
      ),
    ) &&
    source.deck.assets.every((a) => {
      const bytes = images[a.id],
        original = source.images[a.id]!;
      return (
        sameJson(
          a,
          deck.assets.find((v) => v.id === a.id),
        ) &&
        bytes?.length === original.length &&
        bytes.every((b, i) => b === original[i])
      );
    });
  const prefix = `paste-${crypto.randomUUID()}-`;
  // 同じ原本と画像がある資料ではレイアウト参照を保ち、コピー後の本文変更は取り込まない。
  if (compatible) {
    const operations: Operation[] = [];
    const copies = new Map<string, string>();
    for (const [i, slide] of source.deck.slides.entries()) {
      const snapshot = { ...slide, id: `${prefix}s${i}` };
      const copied = duplicateSlide({ ...deck, slides: [...deck.slides, snapshot] }, snapshot.id);
      for (const op of copied) {
        const next = op.type === "insertSlide" ? { ...op, index: index + i } : op;
        if (next.type === "insertSlide") copies.set(slide.id, next.slide.id);
        operations.push(next);
        deck = applyOperation(deck, next).deck;
      }
    }
    const linked = linkCopies(operations, (id) => copies.get(id) ?? (foreign ? undefined : id));
    return { operations: linked, images: {} as Record<string, Uint8Array> };
  }
  const result = planSlideImport(
    deck,
    source.deck,
    source.deck.slides.map((s) => s.id),
    index,
    prefix,
  );
  return {
    operations: result.operations,
    images: Object.fromEntries(Object.entries(result.assetIds).map(([id, original]) => [id, source.images[original]!])),
  };
}

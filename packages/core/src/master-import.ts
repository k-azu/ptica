import { OperationError } from "./apply.ts";
import { mapElementAssets, mapFillAssets } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { walkElements } from "./element-traits.ts";
import { fitDocument } from "./fit-document.ts";
import { copyJson } from "./snapshot.ts";
import { validateDeck } from "./validate.ts";

/**
 * Copies masters with their layouts and images. Those of another slide size are scaled so that all of them goes on the
 * slides of the document. The caller copies the bytes of the images, by the map from the new IDs to those in the source.
 */
export function importMasters(
  deck: Deck,
  original: Deck,
  masterIds: readonly string[],
  idPrefix = "",
): { operations: Operation[]; assetIds: Record<string, string>; masterIds: string[] } {
  if (!/^[A-Za-z0-9._:-]*$/.test(idPrefix)) throw new OperationError("invalid-id", "Use only letters, digits, and ._:- in the ID prefix.");
  const errors = validateDeck(original).filter((d) => d.severity === "error");
  if (errors.length) throw new OperationError("invalid-source", errors.map((e) => e.message).join(" / "));
  const ids = new Set(masterIds);
  if (!ids.size || [...ids].some((id) => !original.masters?.some((m) => m.id === id)))
    throw new OperationError("not-found", "Select a master to import.");
  const chosen = {
    ...original,
    slides: [],
    masters: original.masters!.filter(({ id }) => ids.has(id)),
    masterLayouts: (original.masterLayouts ?? []).filter(({ masterId }) => ids.has(masterId)),
  };
  const source = fitDocument(chosen, deck.slideSize, "contain");
  const copy = copier(deck, idPrefix);
  const operations: Operation[] = [];
  const assetIds: Record<string, string> = {};
  const assets = new Map<string, string>();
  const masters = source.masters!.map((m) => {
    const id = copy.id(m.id);
    copy.mapping.set(m.id, id);
    return { ...copyJson(m), id, theme: copyJson(m.theme ?? source.theme), elements: m.elements.map((e) => copy.element(e)) };
  });
  const layouts = source.masterLayouts!.map((l) => ({
    ...copyJson(l),
    id: copy.id(l.id),
    masterId: copy.mapping.get(l.masterId)!,
    elements: l.elements.map((e) => copy.element(e)),
  }));
  const mapAsset = (sourceId: string) => {
    let id = assets.get(sourceId);
    if (!id) {
      const asset = source.assets.find((a) => a.id === sourceId)!;
      id = copy.id(asset.id);
      assets.set(asset.id, id);
      assetIds[id] = asset.id;
      operations.push({ type: "insertAsset", index: Number.MAX_SAFE_INTEGER, asset: { ...copyJson(asset), id, uri: `asset:${id}` } });
    }
    return id;
  };
  for (const surface of [...masters, ...layouts]) {
    surface.background = mapFillAssets(surface.background, mapAsset);
    surface.elements = surface.elements.map((el) => mapElementAssets(el, mapAsset));
    walkElements(surface.elements, (el) => {
      if (el.placeholder?.sourceId) el.placeholder.sourceId = copy.mapping.get(el.placeholder.sourceId)!;
    });
    surface.elements = copy.reconnect(surface.elements, deck === original);
  }
  operations.push({
    type: "setDeckProps",
    props: {
      masters: [...(deck.masters ?? []), ...masters],
      masterLayouts: [...(deck.masterLayouts ?? []), ...layouts],
    },
  });
  return { operations, assetIds, masterIds: masters.map((m) => m.id) };
}

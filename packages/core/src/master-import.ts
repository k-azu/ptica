import { OperationError } from "./apply.ts";
import { mapElementAssets, mapFillAssets } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { copyJson } from "./snapshot.ts";
import { validateDeck } from "./validate.ts";

/** 原本を独立コピーする。画像実体は戻り値のnewId→sourceIdに従って利用側がコピーする。 */
export function importMasters(
  deck: Deck,
  source: Deck,
  masterIds: readonly string[],
  idPrefix = "",
): { operations: Operation[]; assetIds: Record<string, string>; masterIds: string[] } {
  if (!/^[A-Za-z0-9._:-]*$/.test(idPrefix)) throw new OperationError("invalid-id", "IDの接頭辞には英数字と._:-だけを指定してください");
  const errors = validateDeck(source).filter((d) => d.severity === "error");
  if (errors.length) throw new OperationError("invalid-source", errors.map((e) => e.message).join(" / "));
  if (deck.slideSize.cx !== source.slideSize.cx || deck.slideSize.cy !== source.slideSize.cy)
    throw new OperationError("invalid-size", "取り込み元と文書のスライド寸法を揃えてください");
  const ids = new Set(masterIds);
  if (!ids.size || [...ids].some((id) => !source.masters?.some((m) => m.id === id)))
    throw new OperationError("not-found", "取り込むマスターを選択してください");
  const copy = copier(deck, idPrefix);
  const operations: Operation[] = [];
  const assetIds: Record<string, string> = {};
  const assets = new Map<string, string>();
  const masters = source
    .masters!.filter((m) => ids.has(m.id))
    .map((m) => {
      const id = copy.id(m.id);
      copy.mapping.set(m.id, id);
      return { ...copyJson(m), id, theme: copyJson(m.theme ?? source.theme), elements: m.elements.map((e) => copy.element(e)) };
    });
  const layouts = (source.masterLayouts ?? [])
    .filter((l) => ids.has(l.masterId))
    .map((l) => ({
      ...copyJson(l),
      id: copy.id(l.id),
      masterId: copy.mapping.get(l.masterId)!,
      elements: l.elements.map((e) => copy.element(e)),
    }));
  const remap = (elements: SlideElement[]) => {
    for (const el of elements) {
      if (el.placeholder?.sourceId) el.placeholder.sourceId = copy.mapping.get(el.placeholder.sourceId)!;
      if (el.type === "group") remap(el.children);
    }
  };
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
    remap(surface.elements);
    copy.reconnect(surface.elements, deck === source);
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

import { applyOperation, locateElement, OperationError } from "./apply.ts";
import { mapFillAssets } from "./asset-references.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { pasteElements } from "./element-clipboard.ts";
import { copier } from "./element-copy.ts";
import { createSlide } from "./factory.ts";
import { mapFlowLayout } from "./flow-layout.ts";
import { detachMasterLayout } from "./masters.ts";
import { sameJson } from "./snapshot.ts";
import { resolveThemeReferences, slideTheme } from "./theme.ts";

/** テンプレートの解決済みの見た目を保持し、新しいIDでスライドを挿入する。 */
export function insertTemplateSlide(
  deck: Deck,
  source: Deck,
  sourceSlideId: string,
  id: string,
  index = deck.slides.length,
): { operations: Operation[]; assetIds: Record<string, string> } {
  if (deck.slideSize.cx !== source.slideSize.cx || deck.slideSize.cy !== source.slideSize.cy)
    throw new OperationError("invalid-size", "Template and document slide dimensions must match.");
  const sourceSlide = source.slides.find((s) => s.id === sourceSlideId);
  if (sourceSlide) source = { ...source, theme: slideTheme(source, sourceSlide) };
  if (source.slides.find((s) => s.id === sourceSlideId)?.masterLayoutId)
    for (const op of detachMasterLayout(source, sourceSlideId)) source = applyOperation(source, op).deck;
  const original = source.slides.find((s) => s.id === sourceSlideId);
  if (!original) throw new OperationError("not-found", "Template slide not found.");
  const background = !sameJson(source.theme, deck.theme) ? resolveThemeReferences(original.background, source.theme) : original.background;
  // 背景の画像は要素の貼り付けとは別に写す。挿入の前に登録し、要素の貼り付けと同じIDを使わない。
  const backgroundAssets: Record<string, string> = {};
  const assetOperations: Operation[] = [];
  let working = deck;
  const mappedBackground = mapFillAssets(background, (sourceId) => {
    const asset = source.assets.find((a) => a.id === sourceId);
    if (!asset) throw new OperationError("not-found", "Background image not found.");
    const assetId = copier(working).id(asset.id);
    backgroundAssets[assetId] = asset.id;
    const op: Operation = { type: "insertAsset", index: working.assets.length, asset: { ...asset, id: assetId, uri: `asset:${assetId}` } };
    assetOperations.push(op);
    working = applyOperation(working, op).deck;
    return assetId;
  });
  const slide = { ...createSlide(id), background: mappedBackground, notes: original.notes, ...(original.hidden ? { hidden: true } : {}) };
  const insert: Operation = { type: "insertSlide", index, slide };
  working = applyOperation(working, insert).deck as Deck;
  if (!original.elements.length) return { operations: [...assetOperations, insert], assetIds: backgroundAssets };
  const copy = pasteElements(
    working,
    id,
    source,
    original.elements.map((e) => e.id),
    0,
    0,
  );
  const copied = copy.operations.flatMap((op) => (op.type === "insertElement" ? [op.element] : []));
  for (const [i, el] of original.elements.entries())
    if (el.type === "shape" && el.pageNumber && copied[i]?.type === "shape") copied[i].pageNumber = { ...el.pageNumber };
  const mapping = new Map(original.elements.map((el, i) => [el.id, copied[i]!.id]));
  const layout = original.layout && mapFlowLayout(original.layout, (id) => mapping.get(id));
  return {
    operations: [
      ...assetOperations,
      insert,
      ...copy.operations,
      ...(layout ? [{ type: "setSlideProps" as const, slideId: id, props: { layout } }] : []),
    ],
    assetIds: { ...backgroundAssets, ...copy.assetIds },
  };
}

export type TablePreset = "plain" | "header" | "banded";
/** 結合セルと内容を保ち、テーマ参照の色・文字色・罫線だけを適用する。 */
export function applyTablePreset(deck: Deck, id: string, preset: TablePreset): Operation[] {
  const table = locateElement(deck, id)?.element;
  if (table?.type !== "table" || !["plain", "header", "banded"].includes(preset))
    throw new OperationError("invalid-target", "Specify a table and valid formatting.");
  const cells = table.cells.map((cell) => {
    const header = preset !== "plain" && cell.row === 0;
    const color = { kind: "theme" as const, value: header ? ("lt1" as const) : ("dk1" as const) };
    const border = {
      kind: "solid" as const,
      color: { kind: "theme" as const, value: "lt2" as const },
      width: 9525,
      dash: "solid" as const,
    };
    return {
      ...cell,
      fill: {
        kind: "solid" as const,
        color: {
          kind: "theme" as const,
          value: header ? ("accent1" as const) : preset === "banded" && cell.row % 2 === 0 ? ("lt2" as const) : ("lt1" as const),
        },
      },
      borders: { left: border, right: border, top: border, bottom: border },
      text: {
        ...cell.text,
        paragraphs: cell.text.paragraphs.map((p) => ({
          ...p,
          endStyle: { ...p.endStyle, color, bold: header },
          inlines: p.inlines.map((i) => ({ ...i, style: { ...i.style, color, bold: header } })),
        })),
      },
    };
  });
  return [{ type: "setElementProps", elementId: id, props: { cells } }];
}

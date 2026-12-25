import { applyOperation, type Deck, locateElement, type Operation, sameJson } from "@ptica/core/engine";

type DrawingCheck = { [K in Operation["type"]]: (op: Extract<Operation, { type: K }>) => boolean };

/**
 * 描画用と保存用で表現が変わりうる値（要素の塗り・形状、表のセルの塗り、背景、原本）を運ぶ操作。
 * EditorDrawing の store/resolve は、この表で true になる操作が運ぶ値だけを変換してよい。
 * false の操作は既存の値の移動・削除・文字・寸法・独自データだけを運ぶので、そのまま保存用へ適用できる。
 * Operation を追加すると、この表に分類を足すまで型検査で失敗する。
 */
export const drawingPropertyChecks: DrawingCheck = {
  insertElement: () => true,
  insertSlide: () => true,
  setElementProps: (op) => Object.keys(op.props).some((key) => key !== "frame"),
  setSlideProps: (op) => op.props.background !== undefined,
  setDeckProps: (op) => op.props.masters !== undefined || op.props.masterLayouts !== undefined,
  setMetadata: () => false,
  setCustomData: () => false,
  insertTableAxis: () => false,
  deleteTableAxis: () => false,
  setTableAxisSize: () => false,
  deleteSlide: () => false,
  moveSlide: () => false,
  deleteElement: () => false,
  moveElement: () => false,
  replaceText: () => false,
  formatText: () => false,
  setParagraphProps: () => false,
  setTextBodyProps: () => false,
  insertAsset: () => false,
  deleteAsset: () => false,
};

function hasDrawingProperties(op: Operation): boolean {
  return (drawingPropertyChecks[op.type] as (op: Operation) => boolean)(op);
}

// 描画属性の変更で、保存側では別の拡張スロットが増減する場合もある。
function changedProperties(before: object, after: object): Record<string, unknown> {
  const previous = new Map(Object.entries(before)),
    next = new Map(Object.entries(after));
  const changes: Record<string, unknown> = {};
  for (const key of new Set([...previous.keys(), ...next.keys()])) {
    if (!sameJson(previous.get(key), next.get(key))) changes[key] = next.get(key) ?? null;
  }
  return changes;
}

/** 描画上で計算した操作を正本に戻す。連続する操作は直前の状態を基準にする。 */
export function storeDrawingOperations(store: (deck: Deck) => Deck, document: Deck, view: Deck, operations: Operation[]): Operation[] {
  if (!operations.some(hasDrawingProperties)) return operations;
  return operations.map((op) => {
    view = applyOperation(view, op).deck;
    if (!hasDrawingProperties(op)) {
      document = applyOperation(document, op).deck;
      return op;
    }
    const previous = document;
    document = store(view);
    switch (op.type) {
      case "insertElement":
        return { ...op, element: locateElement(document, op.element.id)!.element };
      case "insertSlide":
        return { ...op, slide: document.slides.find((slide) => slide.id === op.slide.id)! };
      case "setElementProps": {
        const element = locateElement(document, op.elementId)!.element;
        const props = changedProperties(locateElement(previous, op.elementId)!.element, element);
        // A new geometry or routing takes away the path of a connector, unless the operation names the path too.
        if (op.props.connectorPath && element.type === "shape") props.connectorPath = element.connectorPath;
        return { ...op, props };
      }
      case "setSlideProps":
        return { ...op, props: { ...op.props, background: document.slides.find((slide) => slide.id === op.slideId)!.background } };
      case "setDeckProps":
        return {
          ...op,
          props: {
            ...op.props,
            ...(op.props.masters && { masters: document.masters ?? [] }),
            ...(op.props.masterLayouts && { masterLayouts: document.masterLayouts ?? [] }),
          },
        };
      default:
        return op;
    }
  });
}

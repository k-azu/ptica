import { applyOperation, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Frame, ShapeElement, SlideElement, TextBody } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { supportsTransform } from "./element-traits.ts";
import { createImage, createParagraph, createShape, createSlide, createTextBody, createTextBox, createTextRun } from "./factory.ts";
import { mapFlowLayout } from "./flow-layout.ts";
import { imagePlacement } from "./image.ts";
import { applyMasterLayout } from "./masters.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { copyJson } from "./snapshot.ts";
import { createTable } from "./table.ts";

export function addTextBox(
  deck: Deck,
  slideId: string,
  id: string,
  frame: Frame,
  text = "",
  autofit: TextBody["autofit"]["kind"] = "resizeShape",
): Operation[] {
  return insert(
    deck,
    slideId,
    createTextBox(
      id,
      frame,
      createTextBody(
        text.split(/\r\n|\r|\n/).map((line) => createParagraph(line ? [createTextRun(line)] : [])),
        { autofit: { kind: autofit }, wrap: autofit !== "resizeShape" },
      ),
    ),
  );
}
export function addShape(deck: Deck, slideId: string, id: string, frame: Frame, geometry: ShapeElement["geometry"]): Operation[] {
  const line = {
    kind: "solid",
    color: { kind: "theme", value: "dk1" },
    width: 12700,
    dash: "solid",
    headEnd: { type: "none", width: "med", length: "med" },
    tailEnd: { type: "none", width: "med", length: "med" },
  } as const;
  return insert(
    deck,
    slideId,
    createShape(id, geometry, frame, {
      line,
      text: isLineGeometry(geometry) ? null : createTextBody([]),
      ...(isLineGeometry(geometry) ? { fill: { kind: "none" } } : {}),
    }),
  );
}
/** 解決済みの既定値で表を作り、スライドの末尾に挿入する。 */
export function addTable(deck: Deck, slideId: string, id: string, frame: Frame, rows = 3, columns = 3): Operation[] {
  return insert(deck, slideId, createTable(id, frame, rows, columns));
}

/** 登録済みのアセットを配置する。バイト列の取得・保存は利用側が行う。 */
export function addImage(
  deck: Deck,
  slideId: string,
  id: string,
  assetId: string,
  frame: Frame,
  mode: "contain" | "cover" = "contain",
): Operation[] {
  const asset = deck.assets.find((asset) => asset.id === assetId);
  if (!asset) throw new OperationError("not-found", `Image asset not found: ${assetId}`);
  const placement = imagePlacement(frame, asset, mode);
  return insert(deck, slideId, createImage(id, assetId, placement.frame, { crop: placement.crop }));
}

function insert(deck: Deck, slideId: string, element: SlideElement): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "Target slide not found.");
  return [{ type: "insertElement", slideId, parentId: null, index: slide.elements.length, element }];
}

export function duplicateSlide(deck: Deck, slideId: string): Operation[] {
  const index = deck.slides.findIndex((s) => s.id === slideId),
    source = deck.slides[index];
  if (!source) throw new OperationError("not-found", "Slide to duplicate not found.");
  const copy = copier(deck);
  const slide = { ...copyJson(source), id: copy.id(source.id), elements: source.elements.map((e) => copy.element(e)) };
  copy.reconnect(slide.elements);
  if (source.layout) {
    const layout = mapFlowLayout(source.layout, (id) => copy.mapping.get(id));
    if (layout) slide.layout = layout;
    else delete slide.layout;
  }
  return [{ type: "insertSlide", index: index + 1, slide }];
}

export function addSlide(deck: Deck, id: string, index = deck.slides.length, masterLayoutId = deck.defaultMasterLayoutId): Operation[] {
  const layoutId = masterLayoutId;
  const insert: Operation = { type: "insertSlide", index, slide: createSlide(id) };
  if (!layoutId) return [insert];
  return [insert, ...applyMasterLayout(applyOperation(deck, insert).deck, id, layoutId)];
}

export function duplicateElements(deck: Deck, ids: string[], dx = 180000, dy = 180000): Operation[] {
  const copy = copier(deck);
  const chosen = new Set(ids);
  for (const id of chosen) if (!locateElement(deck, id)) throw new OperationError("not-found", `Element not found: ${id}`);
  const operations: Operation[] = [];
  for (const slide of deck.slides) {
    const visit = (elements: SlideElement[], parentId: string | null): void => {
      for (const element of elements) {
        if (chosen.has(element.id))
          operations.push({
            type: "insertElement",
            slideId: slide.id,
            parentId,
            index: Number.MAX_SAFE_INTEGER,
            element: copy.element(element, Math.round(dx), Math.round(dy), true),
          });
        else if (element.type === "group") visit(element.children, element.id);
      }
    };
    visit(slide.elements, null);
  }
  copy.reconnect(operations.flatMap((op) => (op.type === "insertElement" ? [op.element] : [])));
  return operations;
}

export function reorderElements(deck: Deck, ids: string[], order: "front" | "back"): Operation[] {
  const operations: Operation[] = [];
  for (const slide of deck.slides) {
    const visit = (elements: SlideElement[], parentId: string | null) => {
      const selected = elements.filter((e) => ids.includes(e.id));
      for (const e of order === "back" ? selected.toReversed() : selected)
        operations.push({
          type: "moveElement",
          elementId: e.id,
          slideId: slide.id,
          parentId,
          index: order === "back" ? 0 : elements.length - 1,
        });
      for (const e of elements) if (e.type === "group") visit(e.children, e.id);
    };
    visit(slide.elements, null);
  }
  return operations;
}

/** 図形のローカル座標で辺・角を動かす。対向する辺・角を固定する。 */
export function resizeShape(shape: Pick<ShapeElement, "id" | "frame">, direction: string, dx: number, dy: number): Operation[] {
  if (!/^(nw|n|ne|e|se|s|sw|w)$/.test(direction) || !Number.isFinite(dx) || !Number.isFinite(dy))
    throw new OperationError("invalid-resize", "Specify an edge or corner and a finite displacement.");
  const f = shape.frame;
  const cx = Math.max(1, Math.round(f.cx + (direction.includes("w") ? -dx : direction.includes("e") ? dx : 0)));
  const cy = Math.max(1, Math.round(f.cy + (direction.includes("n") ? -dy : direction.includes("s") ? dy : 0)));
  const x = ((cx - f.cx) / 2) * (direction.includes("w") ? -1 : 1) * (f.flipH ? -1 : 1);
  const y = ((cy - f.cy) / 2) * (direction.includes("n") ? -1 : 1) * (f.flipV ? -1 : 1);
  const rad = ((f.rot / 60000) * Math.PI) / 180;
  return [
    {
      type: "setElementProps",
      elementId: shape.id,
      props: {
        frame: {
          ...f,
          cx,
          cy,
          x: Math.round(f.x + f.cx / 2 + x * Math.cos(rad) - y * Math.sin(rad) - cx / 2),
          y: Math.round(f.y + f.cy / 2 + x * Math.sin(rad) + y * Math.cos(rad) - cy / 2),
        },
      },
    },
  ];
}

export function rotateElement(deck: Deck, id: string, angle: number): Operation[] {
  const el = locateElement(deck, id)?.element;
  if (!el || !supportsTransform(el)) throw new OperationError("invalid-target", "Select an element other than a table or chart.");
  if (!Number.isFinite(angle)) throw new OperationError("invalid-angle", "Invalid rotation angle.");
  return [
    {
      type: "setElementProps",
      elementId: id,
      props: { frame: { ...el.frame, rot: ((Math.round(angle) % 21600000) + 21600000) % 21600000 } },
    },
  ];
}

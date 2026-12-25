import { applyOperation, type Changes, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, FlowLayout, ImageElement } from "./drawing-view.ts";
import { createFrame, EMU_PER_POINT } from "./factory.ts";
import { hasImageCrop, imagePlacement, imageSource, visibleImageSize } from "./image.ts";
import { pageNumberElement } from "./page-numbering.ts";
import { sameJson } from "./snapshot.ts";
import { findSurface, isSlide, surfaces } from "./surface.ts";
import { autoFitTextBox, minimumTextHeight, type TextMeasurer } from "./text-fit.ts";

/** 初回と再配置で同じ整数丸め・行高の計算を使う。 */
export function resolveFlowLayout(
  layout: FlowLayout,
  available: number,
  leaf: (node: Extract<FlowLayout, { type: "element" }>, x: number, y: number, width: number, height?: number) => number,
  strict = false,
): void {
  let count = 0;
  const fail = (message: string): never => {
    throw new OperationError("invalid-layout", message);
  };
  const place = (node: FlowLayout, x: number, y: number, available: number, depth: number): number => {
    if (++count > 1000 || depth > 12) fail("Limit the layout to 1000 nodes and 12 levels.");
    const width = node.width ?? available;
    if (width < 1 || !Number.isSafeInteger(width)) fail("No width is left for the layout. Reduce padding or gap, or increase the width.");
    const fixedHeight = node.height;
    if (node.type === "element") return leaf(node, x, y, width, fixedHeight);
    if (node.widths && node.type !== "columns") fail("widths is allowed only on columns.");
    if (node.columns !== undefined && node.type !== "grid") fail("columns is allowed only on grid.");
    const padding = node.padding,
      gap = node.gap;
    const inner = width - padding * 2;
    if (inner <= 0) fail("No width is left after padding.");
    const child = (n: FlowLayout, cx: number, cy: number, w: number) => {
      if (node.type !== "absolute" && (n.x !== undefined || n.y !== undefined)) fail("x and y are allowed only on children of absolute.");
      return place(n, cx, cy, w, depth + 1);
    };
    let height = 0;
    if (node.type === "absolute") {
      for (const n of node.children) {
        if (n.width === undefined) fail("Specify width (pt) for each child of absolute.");
        const dy = n.y ?? 0;
        height = Math.max(height, dy + child(n, x + padding + (n.x ?? 0), y + padding + dy, inner));
      }
    } else if (node.type === "rows") {
      for (const [i, n] of node.children.entries()) {
        if (i) height += gap;
        height += child(n, x + padding, y + padding + height, inner);
      }
    } else {
      const columns = node.type === "columns" ? node.children.length : (node.columns ?? 2);
      const weights =
        node.type === "columns" ? (node.widths ?? Array.from({ length: columns }, () => 1)) : Array.from({ length: columns }, () => 1);
      if (weights.length !== columns) fail("The number of widths must match the number of children.");
      const space = inner - gap * (columns - 1),
        sum = weights.reduce((a, b) => a + b, 0);
      if (space < columns) fail("No column width is left after gap.");
      let used = 0,
        cumulative = 0;
      const widths = weights.map((weight, i) => {
        cumulative += weight;
        const end = i === columns - 1 ? space : Math.round((space * cumulative) / sum);
        const w = end - used;
        used = end;
        return w;
      });
      for (let start = 0; start < node.children.length; start += columns) {
        if (start) height += gap;
        let left = 0,
          rowHeight = 0;
        for (let col = 0; col < columns && start + col < node.children.length; col++) {
          rowHeight = Math.max(rowHeight, child(node.children[start + col]!, x + padding + left, y + padding + height, widths[col]!));
          left += widths[col]! + gap;
        }
        height += rowHeight;
      }
    }
    if (strict && fixedHeight !== undefined && fixedHeight < height + padding * 2)
      fail(`The container height is too small. It needs at least ${Math.ceil(((height + padding * 2) / EMU_PER_POINT) * 100) / 100} pt.`);
    return Math.max(fixedHeight ?? 0, height + padding * 2);
  };
  if (layout.x !== undefined || layout.y !== undefined) fail("Use absolute to position the root.");
  place(layout, 0, 0, available, 0);
}

/** 削除・手動移動した要素を制約から外す。複製ではIDの対応表を渡す。 */
export function mapFlowLayout(layout: FlowLayout, id: (source: string) => string | undefined): FlowLayout | undefined {
  if (layout.type === "element") {
    const next = id(layout.elementId);
    return next === layout.elementId ? layout : next ? { ...layout, elementId: next } : undefined;
  }
  const mapped = layout.children.map((child) => mapFlowLayout(child, id));
  const children = mapped.filter((child): child is FlowLayout => !!child);
  if (!children.length) return undefined;
  if (children.length === layout.children.length && children.every((child, i) => child === layout.children[i])) return layout;
  const widths = layout.widths?.filter((_, i) => !!mapped[i]);
  return { ...layout, children, ...(widths ? { widths } : {}) };
}

/** 保存した配置構造と現在の本文からframeを更新する。固定高さは葉では保持し、コンテナでは下限にする。 */
export function reflowSlide(deck: Deck, slideId: string, measure?: TextMeasurer): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "Slide not found.");
  if (!slide.layout) return [];
  const elements = new Map(slide.elements.map((element) => [element.id, element]));
  const layout = mapFlowLayout(slide.layout, (id) => (elements.has(id) ? id : undefined));
  if (!layout) return [];
  const operations: Operation[] = [];
  resolveFlowLayout(layout, deck.slideSize.cx, (node, x, y, width, fixedHeight) => {
    const el = elements.get(node.elementId)!;
    let height = fixedHeight ?? el.frame.cy;
    if (fixedHeight === undefined && el.type === "shape" && el.text) {
      if (!measure) throw new OperationError("measurement-required", "Reflow requires text measurement.");
      height = minimumTextHeight({ ...el.text, autofit: { kind: "none" } }, width, measure);
    }
    let frame = { ...el.frame, x, y, cx: width, cy: height };
    let crop: ImageElement["crop"] | undefined;
    if (el.type === "image" && node.imageMode) {
      const asset = imageSource(deck, el);
      if (!asset) throw new OperationError("not-found", "Image is not registered.");
      // 全体表示では、指定された切り抜き範囲を保ち、見えている範囲の縦横比で収める。
      const keepCrop = node.imageMode === "contain" && hasImageCrop(el.crop);
      const source = keepCrop ? visibleImageSize(asset, el.crop) : asset;
      height = fixedHeight ?? Math.max(1, Math.round((width * source.pixelHeight) / source.pixelWidth));
      const fit = imagePlacement(createFrame(x, y, width, height), source, node.imageMode);
      frame = { ...frame, x: fit.frame.x, y: fit.frame.y, cx: fit.frame.cx, cy: fit.frame.cy };
      crop = keepCrop ? el.crop : fit.crop;
    }
    if (!sameJson(frame, el.frame) || (crop && el.type === "image" && !sameJson(crop, el.crop)))
      operations.push({ type: "setElementProps", elementId: el.id, preserveLayout: true, props: { frame, ...(crop ? { crop } : {}) } });
    return height;
  });
  return operations;
}

/**
 * Settles the flow layouts and the text boxes that a change reaches, with the same measures and in the same step of
 * undo. The boxes on a layout or a master keep their size until they change themselves.
 */
export function deriveTextBoxLayout(deck: Deck, changes: Changes, measure: TextMeasurer): Operation[] {
  if (changes.scope === "order") return [];
  const allSlides = changes.scope === "all";
  const operations: Operation[] = [],
    changed = new Set(changes.elements);
  const numberIds = new Set(deck.slides.map((slide) => pageNumberElement(slide)?.id).filter((id) => id !== undefined));
  if (!allSlides && changes.elements.length && changes.elements.every((id) => numberIds.has(id))) return [];
  let working = deck;
  for (const surface of surfaces(deck)) {
    const all = allSlides && isSlide(surface);
    if (!all && !changes.slides.includes(surface.id)) continue;
    const managed = new Set<string>();
    if (isSlide(surface) && surface.layout)
      mapFlowLayout(surface.layout, (id) => {
        managed.add(id);
        return id;
      });
    const measureSlide: TextMeasurer = (body, width) => measure(body, width, surface.id);
    const flow = isSlide(surface) ? reflowSlide(working, surface.id, measureSlide) : [];
    for (const op of flow) {
      working = applyOperation(working, op).deck;
      if ("elementId" in op) changed.add(op.elementId);
    }
    operations.push(...flow);
    const visit = (elements: Deck["slides"][number]["elements"], inherited: boolean): void => {
      for (const el of elements) {
        const affected = inherited || changed.has(el.id);
        if (el.type === "group") visit(el.children, affected);
        else if (
          affected &&
          el.type === "shape" &&
          !el.pageNumber &&
          el.text &&
          (!managed.has(el.id) || el.text.autofit.kind === "shrinkText")
        )
          operations.push(...autoFitTextBox(working, el.id, measureSlide));
      }
    };
    visit(findSurface(working, surface.id)!.elements, all);
  }
  return operations;
}

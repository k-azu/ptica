import type { SmartArtCompositeLayout } from "./diagram-schema.ts";
import { OperationError } from "./errors.ts";
import type { Frame } from "./frame.ts";

export { SmartArtCompositeLayout, SmartArtXml } from "./diagram-schema.ts";
export { createVennDefinition, VENN_LAYOUT_ID } from "./venn.ts";

/** compositeの親矩形をaspectで収め、宣言された制約から各表示ノードの矩形を解く。 */
export function smartArtCompositeFrames(layout: SmartArtCompositeLayout, count: number, frame: Frame): Map<string, Frame> {
  const variant = layout.variants.find((v) => v.count === count);
  if (!variant || count > layout.maxChildren)
    throw new OperationError("unsupported-smartart-layout", "No SmartArt layout definition for this item count.");
  const width = Math.min(frame.cx, frame.cy * variant.aspect);
  const height = width / variant.aspect;
  const originX = frame.x + (frame.cx - width) / 2;
  const originY = frame.y + (frame.cy - height) / 2;
  const values = new Map<string, Partial<Record<"l" | "t" | "r" | "b" | "ctrX" | "ctrY" | "w" | "h", number>>>();
  for (const constraint of variant.constraints) {
    const current = values.get(constraint.target) ?? {};
    if (current[constraint.type] !== undefined)
      throw new OperationError("unsupported-smartart-layout", "Multiple SmartArt constraints target the same position.");
    current[constraint.type] = constraint.value ?? constraint.factor * (constraint.reference === "w" ? width : height);
    values.set(constraint.target, current);
  }
  const result = new Map<string, Frame>();
  for (const [target, v] of values) {
    if (v.w === undefined || v.h === undefined || v.w < 0 || v.h < 0)
      throw new OperationError("unsupported-smartart-layout", "Cannot resolve SmartArt width and height constraints.");
    const x = v.l ?? (v.ctrX !== undefined ? v.ctrX - v.w / 2 : v.r !== undefined ? v.r - v.w : undefined);
    const y = v.t ?? (v.ctrY !== undefined ? v.ctrY - v.h / 2 : v.b !== undefined ? v.b - v.h : undefined);
    if (x === undefined || y === undefined || ![x, y, v.w, v.h].every(Number.isFinite))
      throw new OperationError("unsupported-smartart-layout", "Cannot resolve SmartArt position constraints.");
    result.set(target, {
      ...frame,
      x: Math.round(originX + x),
      y: Math.round(originY + y),
      cx: Math.round(v.w),
      cy: Math.round(v.h),
      rot: 0,
      flipH: false,
      flipV: false,
    });
  }
  // compositeの既定配置は、制約の仮想キャンバスではなく表示図形の外接枠を中央へ寄せる。
  // 3項目のベン図は上下の余白が非対称なので、aspectの調整だけではPowerPointとずれる。
  const shapes = variant.slots.flatMap((slot) => {
    const value = result.get(slot.shape);
    return value ? [value] : [];
  });
  if (shapes.length) {
    const left = Math.min(...shapes.map((f) => f.x));
    const top = Math.min(...shapes.map((f) => f.y));
    const right = Math.max(...shapes.map((f) => f.x + f.cx));
    const bottom = Math.max(...shapes.map((f) => f.y + f.cy));
    const dx = Math.round(frame.x + frame.cx / 2 - (left + right) / 2);
    const dy = Math.round(frame.y + frame.cy / 2 - (top + bottom) / 2);
    for (const value of result.values()) {
      value.x += dx;
      value.y += dy;
    }
  }
  return result;
}

/** 各項目数の配置が一意で、すべての図形と本文の制約を解けることを確かめる。 */
export function validCompositeLayout(layout: SmartArtCompositeLayout, count: number, frame: Frame): boolean {
  if (!layout.variants.some((variant) => variant.count === count)) return false;
  const counts = new Set<number>();
  try {
    for (const variant of layout.variants) {
      if (counts.has(variant.count) || variant.slots.length !== variant.count) return false;
      const frames = smartArtCompositeFrames(layout, variant.count, frame);
      if (variant.slots.some((slot) => !frames.has(slot.shape) || !frames.has(slot.text))) return false;
      counts.add(variant.count);
    }
  } catch (error) {
    if (error instanceof OperationError && error.code === "unsupported-smartart-layout") return false;
    throw error;
  }
  return true;
}

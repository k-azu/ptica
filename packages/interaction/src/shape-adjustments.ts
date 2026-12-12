import type { Operation, ShapeElement } from "@ptica/core/app-api";

export interface ShapeHandle {
  index: number;
  kind: "xy" | "polar" | "vertex";
  x: number;
  y: number;
  controls: readonly { axis: "x" | "y" | "radius" | "angle" }[];
}

/** 拡張の調整点を配置し、移動を共有Editorの操作に変換する。座標は図形内のEMU。 */
export interface ShapeAdjustments {
  handles(shape: ShapeElement): readonly ShapeHandle[];
  move(shape: ShapeElement, index: number, point: { x: number; y: number }): Operation[];
}

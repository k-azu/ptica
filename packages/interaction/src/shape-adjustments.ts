import type { Operation, ShapeElement } from "@ptica/core/app-api";

export interface ShapeHandle {
  index: number;
  kind: "xy" | "polar" | "vertex";
  x: number;
  y: number;
  controls: readonly { axis: "x" | "y" | "radius" | "angle" }[];
  /** For a control point of a freeform, the handles of the points whose curve it bends. */
  anchors?: readonly number[];
}

/** 拡張の調整点を配置し、移動を共有Editorの操作に変換する。座標は図形内のEMU。 */
export interface ShapeAdjustments {
  handles(shape: ShapeElement): readonly ShapeHandle[];
  move(shape: ShapeElement, index: number, point: { x: number; y: number }): Operation[];
  /** Adds, bends and removes the points of a freeform. */
  readonly points?: ShapePoints;
}

/** A line or a curve between two points of a freeform. d, x and y are in EMU within the shape. */
export interface ShapeSegment {
  index: number;
  /** Its outline as an SVG path. */
  d: string;
  /** Its middle. */
  x: number;
  y: number;
  curved: boolean;
  /** The handles of the points at its ends, and of its control points. */
  ends: readonly number[];
  controls: readonly number[];
}

/** Without a place, an edit of a segment is about its middle. */
export interface ShapePoints {
  segments(shape: ShapeElement): readonly ShapeSegment[];
  add(shape: ShapeElement, segment: number, place?: { x: number; y: number }): { operations: Operation[]; handle: number };
  bend(shape: ShapeElement, segment: number, by: { x: number; y: number }, place?: { x: number; y: number }): Operation[];
  straighten(shape: ShapeElement, segment: number): Operation[];
  /** undefined when the freeform needs the point. */
  remove(shape: ShapeElement, handle: number): Operation[] | undefined;
}

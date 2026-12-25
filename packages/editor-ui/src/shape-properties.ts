// The numbers that change the outline of a shape, which the yellow handles on the slide change too.
import { createShape, type ShapeElement, type SlideElement, setShapeAdjustments, shapeAdjustmentHandles } from "@ptica/core/app-api";
import { isCurvedConnector, isLineGeometry, locateElement } from "@ptica/core/engine";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { measure, shownNumber, type UnitName } from "./units.ts";

const ARROWS = /^(right|left|up|down|leftRight|upDown)Arrow$/u;
const STAR = /^star\d+$/u;
const ARC = /^(arc|pie|chord|blockArc)$/u;
/** A callout shows the point that it names, which a number tells nobody. */
const CALLOUT = /^(wedge.*|cloud|border|accent|accentBorder|)Callout\d?$|^callout\d$/u;

function adjustmentName({ geometry, customGeometry }: ShapeElement, name: string): string | undefined {
  if (customGeometry) return undefined;
  if (isLineGeometry(geometry)) return isCurvedConnector({ geometry }) ? "曲がる位置" : "折れる位置";
  if (geometry === "roundRect") return "角の丸み";
  if (ARROWS.test(geometry)) return name === "adj1" ? "軸の太さ" : "矢じりの長さ";
  if (STAR.test(geometry)) return "とがり具合";
  if (ARC.test(geometry)) return { adj1: "始まりの角度", adj2: "終わりの角度" }[name];
  return undefined;
}

/** The shape of an element: its own, or the one that an image is cut to. */
export function outlineOf(element: SlideElement | undefined): ShapeElement | undefined {
  if (element?.type === "shape") return element;
  if (element?.type !== "image" || !element.geometry) return undefined;
  return createShape(element.id, element.geometry, element.frame, { adjustments: element.adjustments ?? {} });
}

interface ShapeAdjustmentField {
  readonly name: string;
  readonly label: string;
  readonly value: number;
  readonly min: number;
  readonly max: number;
  readonly unit: UnitName;
}
/** What of the outline can change by a number. */
export function shapeAdjustments(shape: ShapeElement): ShapeAdjustmentField[] {
  if (!shape.customGeometry && CALLOUT.test(shape.geometry)) return [];
  const controls = shapeAdjustmentHandles(shape)
    .filter((handle) => handle.kind !== "vertex")
    .flatMap((handle) => handle.controls);
  const distinct = [...new Map(controls.map((control) => [control.name, control])).values()];
  // The names of a shape with several points of one kind, such as the bends of a connector, get a number.
  const names = distinct.map(({ name }) => adjustmentName(shape, name) ?? "形");
  return distinct.map(({ name, axis, value, min, max }, i) => ({
    name,
    label: names.filter((other) => other === names[i]).length > 1 ? `${names[i]} ${i + 1}` : names[i]!,
    value: Math.max(min, Math.min(max, value)),
    min,
    max,
    unit: axis === "angle" ? "degree" : shape.connectorPath ? "cm" : shape.customGeometry ? "number" : "percent",
  }));
}
export const adjustmentSummary = (adjustments: readonly ShapeAdjustmentField[]): string | undefined => {
  const [first] = adjustments;
  return first && `${first.label} ${measure(first.value, first.unit)}`;
};

export function shapeFields(
  parent: HTMLElement,
  shape: ShapeElement,
  adjustments: readonly ShapeAdjustmentField[],
  apply: ApplyEdit,
): void {
  const fields = new PropertyFields(parent);
  for (const { name, label, value, min, max, unit } of adjustments) {
    // The bend of a connector can go anywhere.
    const limit = (stored: number) => (Math.abs(stored) < 2147483647 ? Number(shownNumber(stored, unit)) : undefined);
    fields.number(name, label, value, { unit, min: limit(min), max: limit(max) });
  }
  fields.onChange(() => {
    const values = Object.fromEntries([...fields.dirty].map((name) => [name, fields.stored(name)]));
    apply((deck) => {
      const own = outlineOf(locateElement(deck, shape.id)?.element);
      return own ? setShapeAdjustments(own, values) : [];
    }, "図形の形状変更");
  });
  if (!shape.customGeometry && Object.keys(shape.adjustments).length)
    fields.link("形を元に戻す", () =>
      apply(() => [{ type: "setElementProps", elementId: shape.id, props: { adjustments: {} } }], "図形の調整をリセット"),
    );
}

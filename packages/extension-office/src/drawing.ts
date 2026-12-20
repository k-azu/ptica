import type { Deck as BasicDeck, PropertyExtension } from "@ptica/core";
import { basicGradient, GradientFill } from "@ptica/drawingml/paint";
import Type from "typebox";
import Value from "typebox/value";
import {
  BASIC_GEOMETRIES,
  CustomGeometry,
  type Deck,
  type Fill,
  type ImageElement,
  OperationError,
  PresetGeometry,
  type ShapeElement,
  type SlideElement,
} from "./app-api.ts";

const supported = new Set<string>(BASIC_GEOMETRIES);
const gradientId = "ptica.office.gradient";
const geometryId = "ptica.office.geometry";
const gradientOptions = Type.Pick(GradientFill, ["path", "tileRect", "flip", "rotWithShape"], { additionalProperties: false });
export const geometryOptions = Type.Object(
  {
    geometry: PresetGeometry,
    adjustments: Type.Optional(Type.Record(Type.String(), Type.Integer())),
    customGeometry: Type.Optional(CustomGeometry),
  },
  { additionalProperties: false },
);

function owns(slot: PropertyExtension | undefined, id: string) {
  return slot?.extension === id && slot.dataVersion === 1;
}
function encodeFill(fill: Fill): Fill {
  if (fill.kind !== "gradient") return fill;
  const base = basicGradient(fill);
  if (base === fill) return fill;
  const { path, tileRect, flip, rotWithShape } = fill;
  return {
    ...base,
    extension: {
      extension: gradientId,
      dataVersion: 1,
      data: {
        ...(path && path !== base.path && { path }),
        ...(tileRect && { tileRect }),
        ...(flip && { flip }),
        ...(rotWithShape !== undefined && { rotWithShape }),
      },
    },
  };
}
export function officeFill(fill: Fill): import("@ptica/core").Fill {
  return encodeFill(fill) as import("@ptica/core").Fill;
}
function decodeFill(fill: Fill): Fill {
  if (!fill.extension || !owns(fill.extension, gradientId)) return fill;
  const { extension, ...base } = fill;
  if (base.kind !== "gradient" || !Value.Check(gradientOptions, extension.data))
    throw new OperationError("extension-data", "Invalid Office gradient data.");
  return { ...base, ...extension.data };
}
type GeometryElement = ShapeElement | ImageElement;
function encodeGeometry(el: GeometryElement): GeometryElement {
  const geometry = el.geometry;
  if (!geometry || (supported.has(geometry) && !(el.type === "shape" && el.customGeometry))) return el;
  const geometryExtension = {
    extension: geometryId,
    dataVersion: 1,
    data: {
      geometry,
      ...(el.adjustments && { adjustments: el.adjustments }),
      ...(el.type === "shape" && el.customGeometry && { customGeometry: el.customGeometry }),
    },
  };
  if (el.type === "image") {
    const { geometry: _, adjustments: __, ...rest } = el;
    return { ...rest, geometryExtension };
  }
  const { customGeometry: _, ...rest } = el;
  return { ...rest, geometry: "rect", adjustments: {}, geometryExtension };
}
/**
 * The properties, in the stored form, that replace the outline of a shape or the crop shape of an image with the given
 * one. The previous freeform, adjustments and extension data do not carry over.
 */
export function geometryProperties(el: GeometryElement, spec: import("typebox").Static<typeof geometryOptions>) {
  const source = { ...el, geometry: spec.geometry, adjustments: spec.adjustments ?? {} };
  delete source.geometryExtension;
  if (source.type === "shape") {
    if (spec.customGeometry) source.customGeometry = spec.customGeometry;
    else delete source.customGeometry;
  } else if (spec.customGeometry) throw new OperationError("extension-input", "Specify preset geometry for the image crop.");
  const encoded = encodeGeometry(source);
  return {
    geometry: encoded.geometry ?? null,
    adjustments: encoded.adjustments ?? null,
    geometryExtension: encoded.geometryExtension ?? null,
  };
}
function decodeGeometry(el: GeometryElement): GeometryElement {
  const slot = el.geometryExtension;
  if (!slot || !owns(slot, geometryId)) return el;
  if (!Value.Check(geometryOptions, slot.data)) throw new OperationError("extension-data", "Invalid Office shape data.");
  const { geometryExtension: _, ...rest } = el;
  if (rest.type === "image" && slot.data.customGeometry) throw new OperationError("extension-data", "Invalid image crop geometry.");
  return { ...rest, ...slot.data };
}

/** 原本・レイアウト・入れ子も、通常のスライドと同じ正本から投影する。 */
function mapDrawing(deck: Deck, fill: (value: Fill) => Fill, geometry: (el: GeometryElement) => GeometryElement): Deck {
  function map<T>(values: T[], fn: (v: T) => T): T[] {
    let result: T[] | undefined;
    for (let i = 0; i < values.length; i++) {
      const value = values[i]!;
      const next = fn(value);
      if (next !== value) {
        result ??= values.slice();
        result[i] = next;
      }
    }
    return result ?? values;
  }
  function element(el: SlideElement): SlideElement {
    if (el.type === "group") {
      const children = map(el.children, element);
      return children === el.children ? el : { ...el, children };
    }
    if (el.type === "table") {
      const cells = map(el.cells, (cell) => {
        const paint = fill(cell.fill);
        return paint === cell.fill ? cell : { ...cell, fill: paint };
      });
      return cells === el.cells ? el : { ...el, cells };
    }
    if (el.type === "shape") {
      const paint = fill(el.fill);
      return geometry(paint === el.fill ? el : { ...el, fill: paint });
    }
    return el.type === "image" ? geometry(el) : el;
  }
  function page<T extends Pick<Deck["slides"][number], "elements" | "background">>(surface: T): T {
    const background = fill(surface.background),
      elements = map(surface.elements, element);
    return background === surface.background && elements === surface.elements ? surface : { ...surface, background, elements };
  }
  const slides = map(deck.slides, page),
    masters = deck.masters && map(deck.masters, page),
    masterLayouts = deck.masterLayouts && map(deck.masterLayouts, page);
  return slides === deck.slides && masters === deck.masters && masterLayouts === deck.masterLayouts
    ? deck
    : { ...deck, slides, ...(masters && { masters }), ...(masterLayouts && { masterLayouts }) };
}
export function storeOfficeDrawing(deck: Deck): BasicDeck {
  return mapDrawing(deck, encodeFill, encodeGeometry) as BasicDeck;
}
export function resolveOfficeDrawing(deck: Deck): Deck {
  return mapDrawing(deck, decodeFill, decodeGeometry);
}

import type { CustomGeometry, PresetGeometry } from "@ptica/drawingml/geometry-schema";
import type { GradientFill } from "@ptica/drawingml/paint";
import type * as S from "./schema.ts";

export * from "./schema.ts";
export type { CustomGeometry, PresetGeometry };
export type Fill = Exclude<S.Fill, { kind: "gradient" }> | (GradientFill & { extension?: S.PropertyExtension });
export type ShapeElement = Omit<S.ShapeElement, "fill" | "geometry"> & {
  fill: Fill;
  geometry: PresetGeometry;
  customGeometry?: CustomGeometry;
};
export type ImageElement = Omit<S.ImageElement, "geometry"> & { geometry?: PresetGeometry };
export type TableCell = Omit<S.TableCell, "fill"> & { fill: Fill };
export type TableElement = Omit<S.TableElement, "cells"> & { cells: TableCell[] };
export type GroupElement = Omit<S.GroupElement, "children"> & { children: SlideElement[] };
export type SlideElement = ShapeElement | ImageElement | TableElement | GroupElement | S.CustomElement;
type Surface<T> = Omit<T, "background" | "elements"> & { background: Fill; elements: SlideElement[] };
export type Slide = Surface<S.Slide>;
export type MasterLayout = Surface<S.MasterLayout>;
export type SlideMaster = Surface<S.SlideMaster>;
export type Deck = Omit<S.Deck, "slides" | "masters" | "masterLayouts"> & {
  slides: Slide[];
  masters?: SlideMaster[];
  masterLayouts?: MasterLayout[];
};
export type TemplateSet = Omit<S.TemplateSet, "deck"> & { deck: Deck };

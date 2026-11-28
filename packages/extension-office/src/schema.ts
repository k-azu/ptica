import * as Ops from "@ptica/core/operations";
import * as Core from "@ptica/core/schema";
import { strictObject as object } from "@ptica/drawingml";
import { CustomGeometry, PresetGeometry } from "@ptica/drawingml/geometry-schema";
import { GradientFill } from "@ptica/drawingml/paint";
import Type, { type Static } from "typebox";

export { CustomGeometry, PresetGeometry };

const [none, solid, gradient, pattern, image] = Core.Fill.anyOf;
export const Fill = Type.Union([
  none,
  solid,
  object({ ...GradientFill.properties, extension: gradient.properties.extension }),
  pattern,
  image,
]);
export const ShapeElement = object({
  ...Core.ShapeElement.properties,
  geometry: PresetGeometry,
  customGeometry: Type.Optional(CustomGeometry),
  fill: Fill,
});
export const ImageElement = object({ ...Core.ImageElement.properties, geometry: Type.Optional(PresetGeometry) });
export const TableCell = object({ ...Core.TableCell.properties, fill: Fill });
export const TableElement = object({ ...Core.TableElement.properties, cells: Type.Array(TableCell, { minItems: 1, maxItems: 10000 }) });
export const SlideElement = Type.Cyclic(
  {
    SlideElement: Type.Union([ShapeElement, ImageElement, TableElement, Core.CustomElement, Type.Ref("GroupElement")]),
    GroupElement: Core.SlideElement.$defs.GroupElement,
  },
  "SlideElement",
);
const surface = { background: Fill, elements: Type.Array(SlideElement) };
export const Slide = object({ ...Core.Slide.properties, ...surface });
export const SlideMaster = object({ ...Core.SlideMaster.properties, ...surface });
export const MasterLayout = object({ ...Core.MasterLayout.properties, ...surface });
export const Deck = object(
  {
    ...Core.Deck.properties,
    slides: Type.Array(Slide),
    masters: Type.Optional(Type.Array(SlideMaster)),
    masterLayouts: Type.Optional(Type.Array(MasterLayout)),
  },
  { title: "cupptx Slide Deck" },
);
export const TemplateSet = object({ ...Core.TemplateSet.properties, deck: Deck });
export const SettableElementProps = object({
  ...Ops.SettableElementProps.properties,
  geometry: Type.Optional(Type.Union([PresetGeometry, Type.Null()])),
  customGeometry: Type.Optional(Type.Union([CustomGeometry, Type.Null()])),
  fill: Type.Optional(Fill),
  children: Type.Optional(Type.Array(SlideElement, { minItems: 1 })),
  cells: Type.Optional(TableElement.properties.cells),
});
export const operations = {
  ...Ops.OPERATIONS,
  insertSlide: object({ ...Ops.InsertSlide.properties, slide: Slide }),
  insertElement: object({ ...Ops.InsertElement.properties, element: SlideElement }),
  setSlideProps: object({
    ...Ops.SetSlideProps.properties,
    props: object({ ...Ops.SetSlideProps.properties.props.properties, background: Type.Optional(Fill) }),
  }),
  setElementProps: object({ ...Ops.SetElementProps.properties, props: SettableElementProps }),
  setDeckProps: object({
    ...Ops.SetDeckProps.properties,
    props: object({
      ...Ops.SetDeckProps.properties.props.properties,
      masters: Type.Optional(Type.Union([Type.Array(SlideMaster), Type.Null()])),
      masterLayouts: Type.Optional(Type.Union([Type.Array(MasterLayout), Type.Null()])),
    }),
  }),
};
export const Operation = Type.Union(Object.values(operations));
export type Operation = Static<(typeof operations)[keyof typeof operations]>;
export type Fill = Static<typeof Fill>;
export type ShapeElement = Static<typeof ShapeElement>;
export type ImageElement = Static<typeof ImageElement>;
export type TableCell = Static<typeof TableCell>;
export type TableElement = Static<typeof TableElement>;
export type SlideElement = Static<typeof SlideElement>;
export type Slide = Static<typeof Slide>;
export type SlideMaster = Static<typeof SlideMaster>;
export type MasterLayout = Static<typeof MasterLayout>;
export type Deck = Static<typeof Deck>;
export type TemplateSet = Static<typeof TemplateSet>;
export type SettableElementProps = Static<typeof SettableElementProps>;

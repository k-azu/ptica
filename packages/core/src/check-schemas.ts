import { type TArray, type TObject, type TSchema, Type } from "typebox";
import { OPERATIONS } from "./operations.ts";
import * as Core from "./schema.ts";
import { schemaChecks } from "./schema-checks.generated.ts";

/** 事前生成する検証器の入力。再帰する子要素は型ごとに検証し、初期化も分割できるようにする。 */
type NamedSchema = "deck" | "templateSet" | "deckHeader" | "slideHeader" | "groupHeader" | "shape" | "image" | "table" | "custom";
// 子を検査しない見出しは再帰定義のGroupElementとは別の型なので、同じ識別子を引き継がない。
type ModelShapes = Record<"TemplateSet" | "ShapeElement" | "ImageElement" | "TableElement" | "CustomElement", TSchema> & {
  Deck: TObject<{ slides: TArray }>;
  Slide: TObject<{ elements: TArray }>;
  SlideElement: TSchema & { $defs: { GroupElement: TObject<{ children: TArray }> } };
};
export function makeCheckSchemas(model: ModelShapes, operations: Readonly<Record<string, TSchema>>): Record<NamedSchema | string, TSchema> {
  const { Deck, TemplateSet, Slide, ShapeElement, ImageElement, TableElement, CustomElement } = model;
  const group = model.SlideElement.$defs.GroupElement;
  return {
    deck: Deck,
    templateSet: TemplateSet,
    deckHeader: { ...Deck, properties: { ...Deck.properties, slides: { ...Deck.properties.slides, items: Type.Unknown() } } },
    slideHeader: { ...Slide, properties: { ...Slide.properties, elements: { ...Slide.properties.elements, items: Type.Unknown() } } },
    groupHeader: Type.Object(
      {
        ...group.properties,
        children: { ...group.properties.children, items: Type.Unknown() },
      },
      { additionalProperties: false },
    ),
    shape: ShapeElement,
    image: ImageElement,
    table: TableElement,
    custom: CustomElement,
    ...Object.fromEntries(Object.entries(operations).map(([name, schema]) => [`op:${name}`, schema])),
  };
}
export const checkSchemas = makeCheckSchemas(Core, OPERATIONS);
export interface ModelValidation {
  commandSchema?(schema: TSchema): TSchema;
  acceptsFocusArea?: boolean;
  checkShape?(shape: import("./drawing-view.ts").ShapeElement, path: (string | number)[]): import("./validate.ts").Diagnostic[];
  schemas: Readonly<Record<string, TSchema>>;
  checks: Readonly<Record<string, (value: unknown) => boolean>>;
  deck: TSchema;
  slide: TSchema;
}
export const coreValidation: ModelValidation = { schemas: checkSchemas, checks: schemaChecks, deck: Core.Deck, slide: Core.Slide };

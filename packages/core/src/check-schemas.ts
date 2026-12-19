import { type TArray, type TObject, type TSchema, Type } from "typebox";
import Value from "typebox/value";
import { OPERATIONS } from "./operations.ts";
import * as Core from "./schema.ts";
import { schemaChecks } from "./schema-checks.generated.ts";
import { copyJson, sameJson } from "./snapshot.ts";

/** 事前生成する検証器の入力。再帰する子要素は型ごとに検証し、初期化も分割できるようにする。 */
type NamedSchema =
  | "deck"
  | "templateSet"
  | "deckHeader"
  | "slideHeader"
  | "groupHeader"
  | "shape"
  | "image"
  | "table"
  | "custom"
  | "customHeader";
// 子を検査しない見出しは再帰定義のGroupElementとは別の型なので、同じ識別子を引き継がない。
type ModelShapes = Record<"TemplateSet" | "ShapeElement" | "ImageElement" | "TableElement" | "CustomElement", TSchema> & {
  Deck: TObject<{ slides: TArray }>;
  Slide: TObject<{ elements: TArray }>;
  SlideElement: TSchema & { $defs: { GroupElement: TObject<{ children: TArray }> } };
};
export function makeCheckSchemas(model: ModelShapes, operations: Readonly<Record<string, TSchema>>): Record<NamedSchema | string, TSchema> {
  const { Deck, TemplateSet, Slide, ShapeElement, ImageElement, TableElement, CustomElement } = model;
  const group = model.SlideElement.$defs.GroupElement;
  const customProperties = (CustomElement as { properties?: Record<string, TSchema> }).properties;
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
    // checkSlideSchema checks the data of a custom element as a JsonValue, apart from the rest of the element. A model with
    // other data checks the whole element.
    ...(customProperties?.data === Core.JsonValue && {
      customHeader: { ...CustomElement, properties: { ...customProperties, data: Type.Unknown() } },
    }),
    ...Object.fromEntries(Object.entries(operations).map(([name, schema]) => [`op:${name}`, schema])),
  };
}
// JSON values have their own generated check, which checkValue uses inside extension schemas.
export const checkSchemas = { ...makeCheckSchemas(Core, OPERATIONS), json: Core.JsonValue };
export interface ModelValidation {
  commandSchema?(schema: TSchema): TSchema;
  acceptsFocusArea?: boolean;
  checkShape?(shape: import("./drawing-view.ts").ShapeElement, path: (string | number)[]): import("./validate.ts").Diagnostic[];
  schemas: Readonly<Record<string, TSchema>>;
  /**
   * Generated checks by name. When customHeader is present, slide checks use it with the JSON value check of the data,
   * and do not call custom. To check custom elements another way, replace custom and leave out customHeader.
   */
  checks: Readonly<Record<string, (value: unknown) => boolean>>;
  deck: TSchema;
  slide: TSchema;
}
export const coreValidation: ModelValidation = { schemas: checkSchemas, checks: schemaChecks, deck: Core.Deck, slide: Core.Slide };
/**
 * The JSON Schema writer of a model that replaces core types, such as the drawing form of the Office extension, and the
 * core types that its documents share by name. ModelValidation.commandSchema can use the writer.
 */
export { commonSchemaNames, createSchemaWriter } from "./json-schema.ts";

/**
 * Whether the value is a JsonValue. It accepts and rejects the same values as Value.Check(JsonValue, value), with a
 * validator generated in advance: TypeBox resolves the recursive reference again at every nested value, which took
 * seconds for a chart with a large data set. Like that check, it looks at own enumerable properties only, so it also
 * accepts objects such as a Date or a Map, which JSON.stringify does not keep.
 */
export function isJsonValue(value: unknown): value is Core.JsonValue {
  return schemaChecks.json!(value);
}

// Registries copy the schemas they receive, so a JsonValue is recognized by its shape rather than by identity.
const jsonDefinitions = copyJson((Core.JsonValue as { $defs: unknown }).$defs);
const jsonRefinement = Object.getOwnPropertyDescriptor(Type.Refine(Type.Unknown(), isJsonValue), "~refine")!;
const fastSchemas = new WeakMap<object, unknown>();
const isJsonNode = (node: object) => {
  const schema = node as { $ref?: unknown; $defs?: unknown };
  return schema.$ref === "JsonValue" && sameJson(schema.$defs, jsonDefinitions);
};

/**
 * Check a value against a schema. The result is the same as Value.Check(schema, value), but each JsonValue in the
 * schema is checked with isJsonValue. Use it for extension data and inputs, which can hold large data sets.
 */
export function checkValue(schema: TSchema, value: unknown): boolean {
  if (!schema || typeof schema !== "object") return Value.Check(schema, value);
  let fast = fastSchemas.get(schema);
  if (!fast) {
    fast = fastJsonApplies(schema, new Set()) ? withFastJson(schema, new Map()) : schema;
    fastSchemas.set(schema, fast);
  }
  return Value.Check(fast as TSchema, value);
}

/**
 * Whether replacing each JsonValue keeps the meaning of the schema. Another reference to JsonValue resolves to the
 * definitions that the replacement removes, and unevaluatedProperties and unevaluatedItems depend on what the
 * reference evaluated. Such schemas are checked as they are.
 */
function fastJsonApplies(node: unknown, seen: Set<object>): boolean {
  if (!node || typeof node !== "object" || seen.has(node)) return true;
  seen.add(node);
  const schema = node as Record<string, unknown>;
  if ("unevaluatedProperties" in schema || "unevaluatedItems" in schema) return false;
  if (isJsonNode(node)) return true;
  if (schema.$ref === "JsonValue") return false;
  return Object.values(schema).every((value) => fastJsonApplies(value, seen));
}

/** Copy only the parts of a schema that contain a JsonValue, and keep the other keywords of each part. */
function withFastJson(node: unknown, seen: Map<object, unknown>): unknown {
  if (!node || typeof node !== "object") return node;
  const known = seen.get(node);
  if (known) return known;
  if (isJsonNode(node)) {
    const { $defs, $ref, "~kind": kind, "~refine": refine, ...rest } = Object.getOwnPropertyDescriptors(node);
    // Refinements of the JsonValue itself still apply, after the check that it is a JsonValue.
    const refinements = [...(jsonRefinement.value as unknown[]), ...((refine?.value as unknown[] | undefined) ?? [])];
    const result = Object.create(Object.getPrototypeOf(node), { ...rest, "~refine": { ...jsonRefinement, value: refinements } }) as object;
    seen.set(node, result);
    return result;
  }
  seen.set(node, node);
  let result: unknown = node;
  if (Array.isArray(node)) {
    // TypeBox checks anyOf, allOf, prefixItems and the like only when they are arrays.
    const items = node.map((item) => withFastJson(item, seen));
    if (items.some((item, index) => item !== node[index])) result = items;
  } else {
    const descriptors = Object.getOwnPropertyDescriptors(node) as Record<PropertyKey, PropertyDescriptor>;
    let changed = false;
    for (const key of Reflect.ownKeys(descriptors)) {
      const descriptor = descriptors[key]!;
      if (!("value" in descriptor)) continue;
      const next = withFastJson(descriptor.value, seen);
      if (next === descriptor.value) continue;
      descriptors[key] = { ...descriptor, value: next };
      changed = true;
    }
    // The schemas of a registry are frozen, so build the copy from descriptors instead of assigning to it.
    if (changed) result = Object.create(Object.getPrototypeOf(node), descriptors) as object;
  }
  seen.set(node, result);
  return result;
}

import { type CustomElement, createFrame, type Frame, type JsonValue as Json, JsonValue, points } from "@ptica/core";
import { ExtensionRegistry, locateElement } from "@ptica/core/app-api";
import { checkValue } from "@ptica/core/validation";
import Type, { type TSchema } from "typebox";
import Value from "typebox/value";
import schema from "vega-lite/vega-lite-schema.json" with { type: "json" };

export const VEGA_LITE_ID = "ptica:vega-lite";
// テーマを既定の配色・フォントに使うようにしたため（-theme1）、複合図を枠内へ中央配置するようにしたため（-fit1）、
// 保存済みの静止画像を作り直す。
export const VEGA_LITE_RENDER_REVISION = "vega-lite-6.5.0-ptica-runtime-6.4.0-interpreter-2.3.2-voronoi-1.1.4-png2-v2-theme1-fit1";
/**
 * 描画時の寸法の決まり方（renderer.ts）。LLMが子グラフのwidth・heightを枠に合わせて調整しないよう、作成・更新の説明に含める。
 */
const VEGA_LITE_SIZING =
  "Single views and layers fit the element frame, ignoring top-level width and height. For concat, facet, and repeat, set child widths and heights as relative sizes. The complete chart, including axes and legends, is scaled proportionally and centered.";
/** 挿入時の既定の大きさ（pt）。作成の縦横比にも使う。 */
const VEGA_LITE_SIZE = { width: 480, height: 300 };
export const VegaLiteData = Type.Object({ spec: Type.Record(Type.String(), JsonValue) }, { additionalProperties: false });
export interface VegaLiteData {
  spec: Record<string, Json>;
}

/** スキーマ評価は動的なコード生成を使わず、VSCodeのCSP内でも検証できる。 */
export function validateVegaLite(data: Json): string[] {
  if (!checkValue(VegaLiteData, data)) return ["Specify a Vega-Lite specification object."];
  const spec = (data as unknown as VegaLiteData).spec;
  if (!Value.Check(schema as unknown as TSchema, spec)) return ["The specification does not conform to the Vega-Lite 6 JSON Schema."];
  const errors: string[] = [];
  const visit = (value: Json, key = ""): void => {
    if (key === "values" || key === "datasets") return;
    if (Array.isArray(value)) {
      for (const entry of value) visit(entry);
      return;
    }
    if (!value || typeof value !== "object") return;
    for (const [name, entry] of Object.entries(value)) {
      if (name === "url" || name === "href") errors.push("Embed data in values or datasets. External URLs are unsupported.");
      if (name === "mark" && (entry === "image" || (entry && typeof entry === "object" && !Array.isArray(entry) && entry.type === "image")))
        errors.push("Image marks are unsupported.");
      if (
        (["expr", "calculate", "filter", "update", "signal"].includes(name) || name.endsWith("Expr")) &&
        typeof entry === "string" &&
        /\b(random|now|sampleNormal|sampleLogNormal|sampleUniform|sampleInteger)\s*\(/.test(entry)
      )
        errors.push("Expressions using the current time or random values prevent reproducible output.");
      if (name === "sample") errors.push("The sample transform prevents reproducible output.");
      visit(entry, name);
    }
  };
  visit(spec);
  return [...new Set(errors)];
}
function assertData(data: VegaLiteData): void {
  const errors = validateVegaLite(data as unknown as Json);
  if (errors.length) throw new Error(errors.join(" / "));
}
export function createVegaLite(id: string, frame: Frame, spec: Record<string, Json>): CustomElement {
  const data = { spec };
  assertData(data);
  return {
    type: "custom",
    id,
    name: "Vega-Lite chart",
    role: "none",
    description: "Interactive chart",
    frame,
    extension: VEGA_LITE_ID,
    dataVersion: 1,
    data,
    references: { assets: {}, elements: {} },
  };
}
export function createVegaLiteExtensions(): ExtensionRegistry {
  const target = (deck: Parameters<ExtensionRegistry["command"]>[1], id: string) => {
    const element = locateElement(deck, id)?.element;
    if (element?.type !== "custom" || element.extension !== VEGA_LITE_ID || element.dataVersion !== 1)
      throw new Error("Editable Vega-Lite chart not found.");
    return element;
  };
  return new ExtensionRegistry({
    elements: [
      {
        id: VEGA_LITE_ID,
        version: 1,
        schema: VegaLiteData,
        validate: validateVegaLite,
        create: {
          description: `Vega-Lite chart. Supply { spec } using Vega-Lite 6 and embed data in data.values or datasets. ${VEGA_LITE_SIZING}`,
          schema: VegaLiteData,
          aspectRatio: VEGA_LITE_SIZE.width / VEGA_LITE_SIZE.height,
          build: (input) => ({ data: input, name: "Vega-Lite chart", description: "Interactive chart" }),
        },
      },
    ],
    commands: [
      {
        name: "vegaLite.insert",
        description: `Insert a Vega-Lite chart using a Vega-Lite 6 spec. Embed data in data.values or datasets. ${VEGA_LITE_SIZING}`,
        schema: Type.Object(
          { slideId: Type.String(), id: Type.String(), spec: Type.Record(Type.String(), JsonValue) },
          { additionalProperties: false },
        ),
        execute(deck, input) {
          const { slideId, id, spec } = input as { slideId: string; id: string; spec: VegaLiteData["spec"] };
          const slide = deck.slides.find((slide) => slide.id === slideId);
          if (!slide) throw new Error("Target slide not found.");
          return [
            {
              type: "insertElement",
              slideId,
              parentId: null,
              index: slide.elements.length,
              element: createVegaLite(
                id,
                createFrame(points(80), points(80), points(VEGA_LITE_SIZE.width), points(VEGA_LITE_SIZE.height)),
                spec,
              ),
            },
          ];
        },
      },
      {
        name: "vegaLite.update",
        description: `Replace the Vega-Lite specification while preserving position and size. ${VEGA_LITE_SIZING}`,
        schema: Type.Object({ elementId: Type.String(), spec: Type.Record(Type.String(), JsonValue) }, { additionalProperties: false }),
        execute(deck, input) {
          const { elementId, spec } = input as { elementId: string; spec: VegaLiteData["spec"] };
          target(deck, elementId);
          assertData({ spec });
          return [{ type: "setCustomData", elementId, dataVersion: 1, data: { spec } }];
        },
      },
      {
        name: "vegaLite.setData",
        description: "Replace top-level data.values, or the named entry in datasets when dataset is specified.",
        schema: Type.Object(
          { elementId: Type.String(), values: Type.Array(JsonValue), dataset: Type.Optional(Type.String()) },
          { additionalProperties: false },
        ),
        execute(deck, input) {
          const { elementId, values, dataset } = input as { elementId: string; values: Json[]; dataset?: string };
          const spec = structuredClone((target(deck, elementId).data as unknown as VegaLiteData).spec);
          if (dataset !== undefined) spec.datasets = { ...(spec.datasets as Record<string, Json> | undefined), [dataset]: values };
          else spec.data = { values };
          assertData({ spec });
          return [{ type: "setCustomData", elementId, dataVersion: 1, data: { spec } }];
        },
      },
      {
        name: "vegaLite.setParameter",
        description:
          "Save the initial value of a top-level named variable parameter. Selection parameters and expressions are unsupported here.",
        schema: Type.Object({ elementId: Type.String(), name: Type.String(), value: JsonValue }, { additionalProperties: false }),
        execute(deck, input) {
          const { elementId, name, value } = input as { elementId: string; name: string; value: Json };
          const spec = structuredClone((target(deck, elementId).data as unknown as VegaLiteData).spec);
          const parameter = (spec.params as Record<string, Json>[] | undefined)?.find((parameter) => parameter.name === name);
          if (!parameter || parameter.select || parameter.expr) throw new Error("No named variable parameter supports saving this value.");
          parameter.value = value;
          assertData({ spec });
          return [{ type: "setCustomData", elementId, dataVersion: 1, data: { spec } }];
        },
      },
    ],
  });
}
export const sampleVegaLiteSpec: VegaLiteData["spec"] = {
  data: {
    values: [
      { category: "A", value: 28 },
      { category: "B", value: 55 },
      { category: "C", value: 43 },
    ],
  },
  mark: { type: "bar", tooltip: true },
  params: [{ name: "minimum", value: 0, bind: { input: "range", min: 0, max: 60, step: 1 } }],
  transform: [{ filter: "datum.value >= minimum" }],
  encoding: { x: { field: "category", type: "nominal", title: "分類" }, y: { field: "value", type: "quantitative", title: "値" } },
};

/**
 * The Vega-Lite extension for createSlideSdk, without rendering. A host that renders slides passes createRenderSdk of
 * @ptica/sdk/render the extension with the renderers of @ptica/extension-vega-lite/renderer:
 * { ...vegaLiteExtension, renderers: createVegaLiteRenderers() }.
 */
export const vegaLiteExtension = { id: VEGA_LITE_ID, model: createVegaLiteExtensions() };

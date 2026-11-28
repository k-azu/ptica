import {
  type CustomElement,
  createFrame,
  ExtensionRegistry,
  type Frame,
  type JsonValue as Json,
  JsonValue,
  locateElement,
  points,
} from "@ptica/core";
import Type, { type TSchema } from "typebox";
import Value from "typebox/value";
import schema from "vega-lite/vega-lite-schema.json" with { type: "json" };

export const VEGA_LITE_ID = "cupptx:vega-lite";
// テーマを既定の配色・フォントに使うようにしたため（-theme1）、複合図を枠内へ中央配置するようにしたため（-fit1）、
// 保存済みの静止画像を作り直す。
export const VEGA_LITE_RENDER_REVISION = "vega-lite-6.5.0-cupptx-runtime-6.4.0-interpreter-2.3.2-voronoi-1.1.4-png2-v2-theme1-fit1";
/**
 * 描画時の寸法の決まり方（renderer.ts）。LLMが子グラフのwidth・heightを枠に合わせて調整しないよう、作成・更新の説明に含める。
 */
const VEGA_LITE_SIZING =
  "単一ビューとlayerは要素の枠に合わせて描く（最上位のwidth・heightは使わない）。concat・facet・repeatは子グラフのwidth・heightで描き、軸・凡例を含む図全体を縦横比を保って枠の中央へ拡縮するため、子グラフの寸法は枠の大きさではなく子グラフ同士の比率として決める";
/** 挿入時の既定の大きさ（pt）。作成の縦横比にも使う。 */
const VEGA_LITE_SIZE = { width: 480, height: 300 };
export const VegaLiteData = Type.Object({ spec: Type.Record(Type.String(), JsonValue) }, { additionalProperties: false });
export interface VegaLiteData {
  spec: Record<string, Json>;
}

/** スキーマ評価は動的なコード生成を使わず、VSCodeのCSP内でも検証できる。 */
export function validateVegaLite(data: Json): string[] {
  if (!Value.Check(VegaLiteData, data)) return ["Vega-Liteの仕様オブジェクトを指定してください"];
  const spec = (data as unknown as VegaLiteData).spec;
  if (!Value.Check(schema as unknown as TSchema, spec)) return ["Vega-Lite 6のJSON Schemaに適合しない仕様です"];
  const errors: string[] = [];
  const visit = (value: Json, key = ""): void => {
    if (key === "values" || key === "datasets") return;
    if (Array.isArray(value)) {
      for (const entry of value) visit(entry);
      return;
    }
    if (!value || typeof value !== "object") return;
    for (const [name, entry] of Object.entries(value)) {
      if (name === "url" || name === "href") errors.push("初版は外部URLを取得しません。データはvaluesまたはdatasetsに埋め込んでください");
      if (name === "mark" && (entry === "image" || (entry && typeof entry === "object" && !Array.isArray(entry) && entry.type === "image")))
        errors.push("初版はimageマークに対応していません");
      if (
        (["expr", "calculate", "filter", "update", "signal"].includes(name) || name.endsWith("Expr")) &&
        typeof entry === "string" &&
        /\b(random|now|sampleNormal|sampleLogNormal|sampleUniform|sampleInteger)\s*\(/.test(entry)
      )
        errors.push("保存・出力を再現するため、現在時刻や乱数を使う式には対応していません");
      if (name === "sample") errors.push("再現可能な出力のためsample変換には対応していません");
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
    name: "Vega-Liteグラフ",
    role: "none",
    description: "操作可能なグラフ",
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
      throw new Error("編集できるVega-Liteグラフがありません");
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
          description: `Vega-Liteグラフ。inputは{ spec }で、specはVega-Lite 6仕様。データはdata.valuesまたはdatasetsへ埋め込む。${VEGA_LITE_SIZING}`,
          schema: VegaLiteData,
          aspectRatio: VEGA_LITE_SIZE.width / VEGA_LITE_SIZE.height,
          build: (input) => ({ data: input, name: "Vega-Liteグラフ", description: "操作可能なグラフ" }),
        },
      },
    ],
    commands: [
      {
        name: "vegaLite.insert",
        description: `Vega-Liteグラフを挿入する。specはVega-Lite 6仕様。データはdata.valuesまたはdatasetsへ埋め込む。${VEGA_LITE_SIZING}`,
        schema: Type.Object(
          { slideId: Type.String(), id: Type.String(), spec: Type.Record(Type.String(), JsonValue) },
          { additionalProperties: false },
        ),
        execute(deck, input) {
          const { slideId, id, spec } = input as { slideId: string; id: string; spec: VegaLiteData["spec"] };
          const slide = deck.slides.find((slide) => slide.id === slideId);
          if (!slide) throw new Error("挿入先スライドがありません");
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
        description: `Vega-Lite仕様を置き換える。位置やサイズは維持する。${VEGA_LITE_SIZING}`,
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
        description: "最上位のdata.valuesを差し替える。dataset指定時はdatasetsの指定名を差し替える",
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
        description: "最上位の名前付き変数パラメーターの初期値を保存する。選択パラメーターや式の保存は対象外",
        schema: Type.Object({ elementId: Type.String(), name: Type.String(), value: JsonValue }, { additionalProperties: false }),
        execute(deck, input) {
          const { elementId, name, value } = input as { elementId: string; name: string; value: Json };
          const spec = structuredClone((target(deck, elementId).data as unknown as VegaLiteData).spec);
          const parameter = (spec.params as Record<string, Json>[] | undefined)?.find((parameter) => parameter.name === name);
          if (!parameter || parameter.select || parameter.expr) throw new Error("値を保存できる名前付き変数パラメーターがありません");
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

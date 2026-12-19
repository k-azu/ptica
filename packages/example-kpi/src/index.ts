import {
  type CustomElement,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createTextBody,
  createTextBox,
  createTextRun,
  type Frame,
  type JsonValue,
  type Operation,
  points,
} from "@ptica/core";
import { customElements, ExtensionRegistry, locateElement } from "@ptica/core/app-api";
import type { DocumentExporter } from "@ptica/ooxml";
import { strToU8 } from "fflate";
import Type, { type Static } from "typebox";
import Value from "typebox/value";

export const KPI_ID = "example:kpi";
export const KpiData = Type.Object(
  {
    title: Type.String({ maxLength: 128 }),
    value: Type.Number({ minimum: -1e12, maximum: 1e12 }),
    unit: Type.String({ maxLength: 32 }),
    color: Type.String({ pattern: "^[0-9A-F]{6}$" }),
  },
  { additionalProperties: false },
);
export type KpiData = Static<typeof KpiData>;
/** 挿入時の既定の大きさ（pt）。作成の縦横比にも使う。 */
const KPI_SIZE = { width: 260, height: 140 };
export function createKpi(id: string, frame: Frame, data: KpiData): CustomElement {
  return {
    type: "custom",
    id,
    name: data.title,
    role: "none",
    description: "KPI card",
    frame,
    extension: KPI_ID,
    dataVersion: 1,
    data,
    references: { assets: {}, elements: {} },
  };
}
export function createKpiExtensions(): ExtensionRegistry {
  return new ExtensionRegistry({
    elements: [
      {
        id: KPI_ID,
        version: 1,
        schema: KpiData,
        create: {
          description: "KPI card with { title, value, unit, color }. Use six uppercase hexadecimal digits for color.",
          schema: KpiData,
          aspectRatio: KPI_SIZE.width / KPI_SIZE.height,
          build: (input) => ({ data: input, name: (input as KpiData).title, description: "KPI card" }),
        },
        migrate: (data, from) => {
          const old = Type.Object(
            { title: Type.String(), amount: Type.Number(), unit: Type.String(), color: Type.String() },
            { additionalProperties: false },
          );
          if (from !== 0 || !Value.Check(old, data)) throw new Error("Invalid legacy KPI data.");
          const source = data as { title: string; amount: number; unit: string; color: string };
          return { title: source.title, value: source.amount, unit: source.unit, color: source.color };
        },
        toNative: (element, { allocateId }) => {
          const data = element.data as KpiData;
          const f = element.frame;
          const background = createShape(
            allocateId(`${element.id}.background`),
            "rect",
            { ...f, rot: 0, flipH: false, flipV: false },
            { fill: { kind: "solid", color: { kind: "rgb", value: data.color } } },
          );
          const text = createTextBox(
            allocateId(`${element.id}.text`),
            createFrame(f.x, f.y, f.cx, f.cy),
            createTextBody(
              [
                createParagraph([createTextRun(data.title, { size: 1800 })]),
                createParagraph([createTextRun(`${data.value} ${data.unit}`, { size: 3200, bold: true })]),
              ],
              { insets: { left: points(12), right: points(12), top: points(10), bottom: points(10) } },
            ),
          );
          const group = createGroup(element.id, [background, text]);
          group.frame = { ...f };
          group.name = element.name;
          return [group];
        },
      },
    ],
    commands: [
      {
        name: "example.kpi.insert",
        description: "Insert a KPI card.",
        schema: Type.Object({ slideId: Type.String(), id: Type.String(), data: KpiData }, { additionalProperties: false }),
        execute: (deck, input) => {
          const { slideId, id, data } = input as { slideId: string; id: string; data: KpiData };
          const slide = deck.slides.find((s) => s.id === slideId);
          if (!slide) throw new Error("Target slide not found.");
          return [
            {
              type: "insertElement",
              slideId,
              parentId: null,
              index: slide.elements.length,
              element: createKpi(id, createFrame(points(80), points(80), points(KPI_SIZE.width), points(KPI_SIZE.height)), data),
            },
          ];
        },
      },
      {
        name: "example.kpi.update",
        description: "Change the value, title, unit, or color of a KPI card.",
        schema: Type.Object({ elementId: Type.String(), data: KpiData }, { additionalProperties: false }),
        execute: (deck, input) => {
          const { elementId, data } = input as { elementId: string; data: JsonValue };
          const el = locateElement(deck, elementId)?.element;
          if (el?.type !== "custom" || el.extension !== KPI_ID || el.dataVersion !== 1) throw new Error("Editable KPI card not found.");
          return [{ type: "setCustomData", elementId, dataVersion: 1, data }] satisfies Operation[];
        },
      },
    ],
  });
}
export const kpiJsonExporter: DocumentExporter = {
  id: "example.kpi.json",
  label: "KPI一覧(JSON)",
  mimeType: "application/json",
  extension: "json",
  export: (deck) => ({
    data: strToU8(
      JSON.stringify(
        customElements(deck)
          .filter((el) => el.extension === KPI_ID)
          .map((el) => ({ id: el.id, data: el.data })),
        null,
        2,
      ),
    ),
    diagnostics: [],
  }),
};

/**
 * The KPI card extension for createSlideSdk, without rendering. A host that renders slides passes createRenderSdk of
 * @ptica/sdk/render the extension with the renderers of @ptica/example-kpi/renderer:
 * { ...kpiExtension, renderers: createKpiRenderers() }.
 */
export const kpiExtension = { id: KPI_ID, model: createKpiExtensions() };

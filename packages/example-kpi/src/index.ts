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
  points,
} from "@ptica/core";
import { customElements, defineCommand, defineCustomElement, ExtensionRegistry, findCustomElement } from "@ptica/core/app-api";
import type { DocumentExporter, SlideExtension } from "@ptica/sdk";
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
const LegacyKpiData = Type.Object(
  { title: Type.String(), amount: Type.Number(), unit: Type.String(), color: Type.String() },
  { additionalProperties: false },
);
const kpiElement = defineCustomElement({
  id: KPI_ID,
  version: 1,
  schema: KpiData,
  create: {
    description: "KPI card with { title, value, unit, color }. Use six uppercase hexadecimal digits for color.",
    schema: KpiData,
    aspectRatio: KPI_SIZE.width / KPI_SIZE.height,
    build: (input) => ({ data: input, name: input.title, description: "KPI card" }),
  },
  migrate(data, from) {
    if (from !== 0 || !Value.Check(LegacyKpiData, data)) throw new Error("Invalid legacy KPI data.");
    return { title: data.title, value: data.amount, unit: data.unit, color: data.color };
  },
  toNative(element, { allocateId }) {
    const { data, frame: f } = element;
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
});
export function createKpiExtensions(): ExtensionRegistry {
  return new ExtensionRegistry({
    elements: [kpiElement],
    commands: [
      defineCommand({
        name: "example.kpi.insert",
        description: "Insert a KPI card.",
        schema: Type.Object({ slideId: Type.String(), id: Type.String(), data: KpiData }, { additionalProperties: false }),
        execute(deck, { slideId, id, data }) {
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
      }),
      defineCommand({
        name: "example.kpi.update",
        description: "Change the value, title, unit, or color of a KPI card.",
        schema: Type.Object({ elementId: Type.String(), data: KpiData }, { additionalProperties: false }),
        execute(deck, { elementId, data }) {
          if (!findCustomElement(deck, elementId, kpiElement)) throw new Error("Editable KPI card not found.");
          return [{ type: "setCustomData", elementId, dataVersion: 1, data }];
        },
      }),
    ],
  });
}
const kpiJsonExporter: DocumentExporter = {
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
 * The KPI card extension for createSlideSdk, without rendering, with its export of the cards to JSON. A host that renders
 * slides passes kpiRenderExtension of @ptica/example-kpi/renderer to createRenderSdk instead.
 */
export const kpiExtension = { id: KPI_ID, model: createKpiExtensions(), exporters: [kpiJsonExporter] } satisfies SlideExtension;

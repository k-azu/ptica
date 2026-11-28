import type { ExtensionRegistry } from "@ptica/core/engine";
import Value from "typebox/value";
import type { Command } from "./definitions.ts";

export const annotationExample = {
  type: "annotateImage",
  id: "callout-save",
  imageId: "screenshot",
  region: { x: 820, y: 40, width: 120, height: 48 },
  line: { color: "FF0000", width: 2 },
  label: { text: "Use Save to confirm changes." },
} satisfies Extract<Command, { type: "annotateImage" }>;

export const nativeChartExample = {
  type: "addContent",
  slideId: "slide-1",
  content: {
    type: "custom",
    extension: "cupptx.chart",
    id: "shipment-chart",
    x: 80,
    y: 110,
    width: 440,
    height: 280,
    input: {
      kind: "bar",
      title: "Shipments",
      categories: ["East", "West"],
      series: [{ name: "Shipments", values: [24, 32], color: { kind: "theme", value: "accent1" } }],
    },
  },
} satisfies Extract<Command, { type: "addContent" }>;

export function nativeChartCreation(extensions: ExtensionRegistry) {
  const { extension, input } = nativeChartExample.content;
  const create = extensions.definition(extension)?.create;
  return create && Value.Check(create.schema, input) ? create : undefined;
}

import { ExtensionRegistry } from "@ptica/core";
import { CustomRendererRegistry } from "@ptica/renderer";
import { BAR_CHART_ID, barChartExtension, barChartReader, barChartWriter } from "./index.ts";
import { barChartRenderer } from "./renderer.ts";

export const barChartPlugin = {
  id: BAR_CHART_ID,
  model: new ExtensionRegistry(barChartExtension),
  renderers: new CustomRendererRegistry([barChartRenderer]),
  import: { readers: [barChartReader] },
  export: { writers: [barChartWriter] },
};

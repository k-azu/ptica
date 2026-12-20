// The rendering of charts. Hosts pass chartRenderExtension to createRenderSdk. renderChart draws chart data as SVG, for
// extensions that show their own data as a chart, such as the bar chart example.
export { chartRenderExtension, renderChart } from "./chart.ts";

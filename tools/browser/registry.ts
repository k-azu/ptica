export type ServerName = "playground" | "table" | "large" | "preview";
export interface BrowserCheck {
  file: string;
  place: "A" | "C";
  servers: ServerName[];
  /** 測定中に他の検証のCPU負荷や描画を混ぜない。 */
  isolated?: boolean;
}
export const checks: Record<string, BrowserCheck> = {
  "editing-layout-check": { file: "tools/visual/editing-layout-check.ts", place: "C", servers: [] },
  "chart-style-check": { file: "tools/checks/charts/chart-style-check.ts", place: "A", servers: ["playground"] },
  "venn-insert-check": { file: "tools/checks/charts/venn-insert-check.ts", place: "A", servers: ["playground"] },
  "freeform-insert-check": { file: "tools/checks/drawing/freeform-insert-check.ts", place: "A", servers: ["playground"] },
  "feature-panel-check": { file: "tools/checks/editor/feature-panel-check.ts", place: "A", servers: ["playground"] },
  "bubble-data-check": { file: "tools/checks/charts/bubble-data-check.ts", place: "A", servers: ["playground"] },
  "smartart-check": { file: "tools/checks/charts/smartart-check.ts", place: "A", servers: ["playground"] },
  "scatter-series-check": { file: "tools/checks/charts/scatter-series-check.ts", place: "A", servers: ["playground"] },
  "gradient-tile-check": { file: "tools/checks/drawing/gradient-tile-check.ts", place: "A", servers: ["playground"] },
  "text-caps-check": { file: "tools/checks/text/text-caps-check.ts", place: "A", servers: ["playground"] },
  "autofit-import-check": { file: "tools/checks/text/autofit-import-check.ts", place: "A", servers: ["playground"] },
  "vertical-text-check": { file: "tools/checks/text/vertical-text-check.ts", place: "A", servers: ["playground"] },
  "freeform-check": { file: "tools/checks/drawing/freeform-check.ts", place: "A", servers: ["playground"] },
  "image-tile-check": { file: "tools/checks/drawing/image-tile-check.ts", place: "A", servers: [] },
  "path-gradient-check": { file: "tools/checks/drawing/path-gradient-check.ts", place: "A", servers: [] },
  "pdf-print-check": { file: "tools/visual/print-check.ts", place: "A", servers: [] },
  "authoring-check": {
    file: "tools/checks/editor/authoring-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "autofit-check": {
    file: "tools/checks/text/autofit-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "bullet-check": {
    file: "tools/checks/text/bullet-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "bullet-options-check": {
    file: "tools/checks/text/bullet-options-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "bullet-spacing-check": {
    file: "tools/checks/text/bullet-spacing-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "chart-check": {
    file: "tools/checks/charts/chart-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "clipboard-image-check": {
    file: "tools/checks/editor/clipboard-image-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "color-check": {
    file: "tools/checks/drawing/color-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "complexity-check": {
    file: "tools/checks/performance/complexity-check.ts",
    isolated: true,
    place: "A",
    servers: ["playground"],
  },
  "connector-check": {
    file: "tools/checks/drawing/connector-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "context-check": {
    file: "tools/checks/editor/context-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "editing-check": {
    file: "tools/checks/editor/editing-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "format-check": {
    file: "tools/checks/text/format-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "ime-check": {
    file: "tools/checks/text/ime-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "inspector-check": {
    file: "tools/checks/editor/inspector-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "interaction-perf": {
    file: "tools/checks/performance/interaction-perf.ts",
    place: "C",
    servers: ["playground"],
  },
  "llm-check": {
    file: "tools/checks/editor/llm-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "marquee-check": {
    file: "tools/checks/editor/marquee-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "masters-check": {
    file: "tools/checks/editor/masters-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "slide-options-check": {
    file: "tools/checks/editor/slide-options-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "media-check": {
    file: "tools/checks/editor/media-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "object-check": {
    file: "tools/checks/editor/object-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "page-numbering-check": {
    file: "tools/checks/editor/page-numbering-check.ts",
    isolated: true,
    place: "A",
    servers: ["playground"],
  },
  "panel-focus-check": {
    file: "tools/checks/text/panel-focus-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "retention-check": {
    file: "tools/checks/performance/retention-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "scale-check": {
    file: "tools/checks/editor/scale-check.ts",
    place: "C",
    servers: ["playground"],
  },
  "sdk-quality-check": {
    file: "tools/checks/sdk/sdk-quality-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "sections-check": {
    file: "tools/checks/editor/sections-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "selection-check": {
    file: "tools/checks/text/selection-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "shape-adjustments-check": {
    file: "tools/checks/drawing/shape-adjustments-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "shapes-check": {
    file: "tools/checks/drawing/shapes-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "slide-import-check": {
    file: "tools/checks/editor/slide-import-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "slide-move-check": {
    file: "tools/checks/editor/slide-move-check.ts",
    place: "C",
    servers: ["playground"],
  },
  "table-check": {
    file: "tools/checks/table/table-check.ts",
    place: "A",
    servers: ["table"],
  },
  "table-edit-check": {
    file: "tools/checks/table/table-edit-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "table-measure-check": {
    file: "tools/checks/table/table-measure-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "text-entry-check": {
    file: "tools/checks/text/text-entry-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "ui-check": {
    file: "tools/checks/editor/ui-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "vega-lite-check": {
    file: "tools/checks/charts/vega-lite-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "vega-lite-nearest-check": {
    file: "tools/checks/charts/vega-lite-nearest-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "scroll-check": { file: "tools/checks/editor/scroll-check.ts", place: "A", servers: ["playground"] },
  "sdk-canvas-check": {
    file: "tools/checks/sdk/sdk-canvas-check.ts",
    place: "A",
    servers: [],
  },
  "render-check": {
    file: "tools/checks/drawing/render-check.ts",
    place: "C",
    servers: [],
  },
  "import-pptx-browser-check": {
    file: "tools/import-pptx/browser-check.ts",
    place: "C",
    servers: [],
  },
  "import-pptx-preview-check": {
    file: "tools/import-pptx/preview-check.ts",
    place: "A",
    servers: ["preview"],
  },
  "layout-check": {
    file: "tools/visual/layout-check.ts",
    place: "A",
    servers: [],
  },
  "alignment-check": {
    file: "tools/visual/alignment-check.ts",
    place: "A",
    servers: [],
  },
  "view-check": {
    file: "tools/visual/view-check.ts",
    place: "A",
    servers: [],
  },
  "bullet-defaults-check": {
    file: "tools/visual/bullet-defaults-check.ts",
    place: "C",
    servers: [],
  },
  "bullet-indent-check": {
    file: "tools/visual/bullet-indent-check.ts",
    place: "C",
    servers: [],
  },
  "bullet-reference-check": {
    file: "tools/visual/bullet-reference-check.ts",
    place: "C",
    servers: [],
  },
  "perf-check": {
    file: "tools/checks/performance/perf-check.ts",
    place: "C",
    servers: ["playground", "large"],
  },
  visual: {
    file: "tools/visual/visual.spec.ts",
    place: "C",
    servers: [],
  },
};

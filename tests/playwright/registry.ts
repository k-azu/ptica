export type ServerName = "playground" | "table";
export interface BrowserCheck {
  file: string;
  place: "A" | "C";
  servers: ServerName[];
  /** 測定中に他の検証のCPU負荷や描画を混ぜない。 */
  isolated?: boolean;
}
export const checks: Record<string, BrowserCheck> = {
  "mcp-visual-grading-check": { file: "tests/browser/charts/mcp-visual-grading-check.ts", place: "A", servers: [] },
  "editing-layout-check": { file: "tests/visual/editing-layout-check.ts", place: "C", servers: [] },
  "chart-data-check": { file: "tests/browser/charts/chart-data-check.ts", place: "A", servers: ["playground"] },
  "chart-style-check": { file: "tests/browser/charts/chart-style-check.ts", place: "A", servers: ["playground"] },
  "venn-insert-check": { file: "tests/browser/charts/venn-insert-check.ts", place: "A", servers: ["playground"] },
  "freeform-insert-check": { file: "tests/browser/drawing/freeform-insert-check.ts", place: "A", servers: ["playground"] },
  "feature-panel-check": { file: "tests/browser/editor/feature-panel-check.ts", place: "A", servers: ["playground"] },
  "bubble-data-check": { file: "tests/browser/charts/bubble-data-check.ts", place: "A", servers: ["playground"] },
  "smartart-check": { file: "tests/browser/charts/smartart-check.ts", place: "A", servers: ["playground"] },
  "scatter-series-check": { file: "tests/browser/charts/scatter-series-check.ts", place: "A", servers: ["playground"] },
  "gradient-tile-check": { file: "tests/browser/drawing/gradient-tile-check.ts", place: "A", servers: ["playground"] },
  "text-caps-check": { file: "tests/browser/text/text-caps-check.ts", place: "A", servers: ["playground"] },
  "autofit-import-check": { file: "tests/browser/text/autofit-import-check.ts", place: "A", servers: ["playground"] },
  "vertical-text-check": { file: "tests/browser/text/vertical-text-check.ts", place: "A", servers: ["playground"] },
  "freeform-check": { file: "tests/browser/drawing/freeform-check.ts", place: "A", servers: ["playground"] },
  "image-tile-check": { file: "tests/browser/drawing/image-tile-check.ts", place: "A", servers: [] },
  "path-gradient-check": { file: "tests/browser/drawing/path-gradient-check.ts", place: "A", servers: [] },
  "pdf-print-check": { file: "tests/visual/print-check.ts", place: "A", servers: [] },
  "authoring-check": {
    file: "tests/browser/editor/authoring-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "autofit-check": {
    file: "tests/browser/text/autofit-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "bullet-check": {
    file: "tests/browser/text/bullet-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "bullet-options-check": {
    file: "tests/browser/text/bullet-options-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "bullet-spacing-check": {
    file: "tests/browser/text/bullet-spacing-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "chart-check": {
    file: "tests/browser/charts/chart-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "clipboard-image-check": {
    file: "tests/browser/editor/clipboard-image-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "color-check": {
    file: "tests/browser/drawing/color-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "complexity-check": {
    file: "tests/browser/performance/complexity-check.ts",
    isolated: true,
    place: "A",
    servers: ["playground"],
  },
  "connector-check": {
    file: "tests/browser/drawing/connector-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "connector-kind-check": { file: "tests/browser/drawing/connector-kind-check.ts", place: "A", servers: ["playground"] },
  "context-check": {
    file: "tests/browser/editor/context-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "editing-check": {
    file: "tests/browser/editor/editing-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "narrow-check": { file: "tests/browser/editor/narrow-check.ts", place: "A", servers: ["playground"] },
  "touch-check": { file: "tests/browser/editor/touch-check.ts", place: "A", servers: ["playground"] },
  "areas-check": { file: "tests/browser/editor/areas-check.ts", place: "A", servers: ["playground"] },
  "list-touch-check": { file: "tests/browser/editor/list-touch-check.ts", place: "A", servers: ["playground"] },
  "format-check": {
    file: "tests/browser/text/format-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "ime-check": {
    file: "tests/browser/text/ime-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "inspector-check": {
    file: "tests/browser/editor/inspector-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "interaction-perf": {
    file: "tests/browser/performance/interaction-perf.ts",
    place: "C",
    servers: ["playground"],
  },
  "llm-check": {
    file: "tests/browser/editor/llm-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "review-check": { file: "tests/browser/editor/review-check.ts", place: "A", servers: ["playground"] },
  "editing-modes-check": { file: "tests/browser/editor/editing-modes-check.ts", place: "A", servers: ["playground"] },
  "bubble-check": { file: "tests/browser/editor/bubble-check.ts", place: "A", servers: ["playground"] },
  "handles-check": { file: "tests/browser/editor/handles-check.ts", place: "A", servers: ["playground"] },
  "menus-check": { file: "tests/browser/editor/menus-check.ts", place: "A", servers: ["playground"] },
  "moving-check": { file: "tests/browser/editor/moving-check.ts", place: "A", servers: ["playground"] },
  "selecting-check": { file: "tests/browser/editor/selecting-check.ts", place: "A", servers: ["playground"] },
  "placing-check": { file: "tests/browser/editor/placing-check.ts", place: "A", servers: ["playground"] },
  "marquee-check": {
    file: "tests/browser/editor/marquee-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "masters-check": {
    file: "tests/browser/editor/masters-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "slide-options-check": {
    file: "tests/browser/editor/slide-options-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "media-check": {
    file: "tests/browser/editor/media-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "object-check": {
    file: "tests/browser/editor/object-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "page-numbering-check": {
    file: "tests/browser/editor/page-numbering-check.ts",
    isolated: true,
    place: "A",
    servers: ["playground"],
  },
  "panel-focus-check": {
    file: "tests/browser/text/panel-focus-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "retention-check": {
    file: "tests/browser/performance/retention-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "scale-check": {
    file: "tests/browser/editor/scale-check.ts",
    place: "C",
    servers: ["playground"],
  },
  "sdk-quality-check": {
    file: "tests/browser/sdk/sdk-quality-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "sections-check": {
    file: "tests/browser/editor/sections-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "selection-check": {
    file: "tests/browser/text/selection-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "shape-adjustments-check": {
    file: "tests/browser/drawing/shape-adjustments-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "shapes-check": {
    file: "tests/browser/drawing/shapes-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "slide-paste-check": {
    file: "tests/browser/editor/slide-paste-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "slide-move-check": {
    file: "tests/browser/editor/slide-move-check.ts",
    place: "C",
    servers: ["playground"],
  },
  "table-check": {
    file: "tests/browser/table/table-check.ts",
    place: "A",
    servers: ["table"],
  },
  "table-marks-check": { file: "tests/browser/table/table-marks-check.ts", place: "A", servers: ["playground"] },
  "table-edit-check": {
    file: "tests/browser/table/table-edit-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "vertical-cell-check": { file: "tests/browser/table/vertical-cell-check.ts", place: "A", servers: ["playground"] },
  "table-measure-check": {
    file: "tests/browser/table/table-measure-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "text-entry-check": {
    file: "tests/browser/text/text-entry-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "ui-check": {
    file: "tests/browser/editor/ui-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "vega-lite-check": {
    file: "tests/browser/charts/vega-lite-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "vega-lite-nearest-check": {
    file: "tests/browser/charts/vega-lite-nearest-check.ts",
    place: "A",
    servers: ["playground"],
  },
  "theme-sets-check": { file: "tests/browser/editor/theme-sets-check.ts", place: "A", servers: ["playground"] },
  "theme-check": { file: "tests/browser/editor/theme-check.ts", place: "A", servers: ["playground"] },
  "scroll-check": { file: "tests/browser/editor/scroll-check.ts", place: "A", servers: ["playground"] },
  "footer-check": { file: "tests/browser/editor/footer-check.ts", place: "A", servers: ["playground"] },
  "link-popover-check": { file: "tests/browser/editor/link-popover-check.ts", place: "A", servers: ["playground"] },
  "overflow-marks-check": { file: "tests/browser/editor/overflow-marks-check.ts", place: "A", servers: ["playground"] },
  "present-check": { file: "tests/browser/editor/present-check.ts", place: "A", servers: ["playground"] },
  "search-check": { file: "tests/browser/editor/search-check.ts", place: "A", servers: ["playground"] },
  "export-check": { file: "tests/browser/editor/export-check.ts", place: "A", servers: ["playground"] },
  "sdk-canvas-check": {
    file: "tests/browser/sdk/sdk-canvas-check.ts",
    place: "A",
    servers: [],
  },
  "render-check": {
    file: "tests/browser/drawing/render-check.ts",
    place: "C",
    servers: [],
  },
  "import-pptx-browser-check": {
    file: "tests/import-pptx/browser-check.ts",
    place: "A",
    servers: [],
  },
  "layout-check": {
    file: "tests/visual/layout-check.ts",
    place: "A",
    servers: [],
  },
  "alignment-check": {
    file: "tests/visual/alignment-check.ts",
    place: "A",
    servers: [],
  },
  "view-check": {
    file: "tests/visual/view-check.ts",
    place: "A",
    servers: [],
  },
  "bullet-defaults-check": {
    file: "tests/visual/bullet-defaults-check.ts",
    place: "C",
    servers: [],
  },
  "bullet-indent-check": {
    file: "tests/visual/bullet-indent-check.ts",
    place: "C",
    servers: [],
  },
  "bullet-reference-check": {
    file: "tests/visual/bullet-reference-check.ts",
    place: "C",
    servers: [],
  },
  visual: {
    file: "tests/visual/visual.spec.ts",
    place: "C",
    servers: [],
  },
};

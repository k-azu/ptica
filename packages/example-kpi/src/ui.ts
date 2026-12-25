import type { CustomElement } from "@ptica/core";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { KPI_ID, type KpiData } from "./index.ts";
import { kpiRenderExtension } from "./renderer.ts";

// 参考実装（StandardEditor）の書式パネルへの対応。編集は本体の example.kpi.update Command で行う。
const kpiUi: EditorUiExtension = {
  id: KPI_ID,
  label: "KPIカード",
  bubble: (element, ui) => [{ id: "values", label: "値を編集", icon: "edit", run: () => ui.selectTab(element.id, "style") }],
  customElement: {
    version: 1,
    properties(host, element: CustomElement<KpiData>, { canvas }) {
      const { data } = element;
      // 書式パネルの他の節と同じ見た目にするため、共通の PropertyFields で節と欄を作る。
      const fields = new PropertyFields(host, "KPI");
      for (const [key, label] of [
        ["title", "KPIの見出し"],
        ["value", "KPIの値"],
        ["unit", "KPIの単位"],
        ["color", "KPIの色"],
      ] as const) {
        const input = fields.input(key, label, String(data[key]), key === "value" ? "number" : "text", { wide: key === "title" });
        // An empty or non-numeric value fails validation, and fields.onChange then skips the change.
        if (key === "value") input.required = true;
      }
      fields.onChange(() => {
        canvas.executeCommand("example.kpi.update", {
          elementId: element.id,
          data: {
            title: fields.value("title"),
            value: fields.number("value"),
            unit: fields.value("unit"),
            color: fields.value("color").toUpperCase(),
          },
        });
      });
    },
  },
};

/** The KPI card extension for createEditorSdk: kpiRenderExtension with its format panel. */
export const kpiEditorExtension = { ...kpiRenderExtension, ui: [kpiUi] } satisfies EditorExtension;

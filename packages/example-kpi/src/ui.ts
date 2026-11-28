import { type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { KPI_ID, type KpiData } from "./index.ts";

// 参考実装（StandardEditor）の書式パネルへの対応。編集は本体の example.kpi.update Command で行う。
export const kpiUi: EditorUiExtension = {
  id: KPI_ID,
  version: 1,
  label: "KPIカード",
  properties(host, element, canvas) {
    const data = element.data as KpiData;
    // 書式パネルの他の節と同じ見た目にするため、共通の PropertyFields で節と欄を作る。
    const fields = new PropertyFields(host, "KPI");
    for (const [key, label] of [
      ["title", "KPIの見出し"],
      ["value", "KPIの値"],
      ["unit", "KPIの単位"],
      ["color", "KPIの色"],
    ] as const) {
      const input = fields.input(key, label, String(data[key]), key === "value" ? "number" : "text");
      if (key === "title") input.closest("label")!.classList.add("pg-field-wide");
    }
    const onChange = () => {
      canvas.executeCommand("example.kpi.update", {
        elementId: element.id,
        data: {
          title: fields.value("title"),
          value: Number(fields.value("value")),
          unit: fields.value("unit"),
          color: fields.value("color").toUpperCase(),
        },
      });
    };
    for (const input of fields.fields.values()) input.onchange = onChange;
    return () => {
      for (const input of fields.fields.values()) input.onchange = null;
    };
  },
};

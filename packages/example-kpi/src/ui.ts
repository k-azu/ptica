import type { CustomElement } from "@ptica/core";
import { themedDeck } from "@ptica/core/app-api";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { KPI_ID, type KpiData } from "./index.ts";
import { kpiRenderExtension } from "./renderer.ts";

// The insertion and the format panel of the standard editor. The panel edits with the command example.kpi.update of the
// extension.
const kpiUi: EditorUiExtension = {
  id: KPI_ID,
  label: "KPIカード",
  insert: {
    label: "KPIカード",
    run: ({ canvas }) =>
      canvas.place({
        kind: "custom",
        extension: KPI_ID,
        input: { title: "売上", value: 120, unit: "万円", color: "E8F0FF" } satisfies KpiData,
        name: "KPIカード",
      }),
  },
  bubble: (element, ui) => [{ id: "values", label: "値を編集", icon: "edit", run: () => ui.showSection(element.id, "kpi") }],
  customElement: { version: 1 },
  sections(element, { canvas }) {
    const { id, data } = element as CustomElement<KpiData>;
    return [
      {
        id: "kpi",
        title: "KPI",
        summary: `${data.value}${data.unit}`,
        open: true,
        render(host) {
          const { theme } = themedDeck(canvas.editor.deck, canvas.state.slideId);
          // PropertyFields gives the fields the look and the keys of the other sections.
          const fields = new PropertyFields(host);
          fields.input("title", "KPIの見出し", data.title, "text", { caption: "見出し" });
          fields.number("value", "KPIの値", data.value, { caption: "値" });
          fields.input("unit", "KPIの単位", data.unit, "text", { caption: "単位" });
          fields.color("color", "KPIの色", { kind: "rgb", value: data.color }, theme, { caption: "色", opaque: true });
          fields.onChange(() => {
            canvas.executeCommand("example.kpi.update", {
              elementId: id,
              data: {
                title: fields.value("title"),
                value: fields.stored("value"),
                unit: fields.value("unit"),
                color: fields.value("color").slice(1).toUpperCase(),
              },
            });
          });
        },
      },
    ];
  },
};

/** The KPI card extension for createEditorSdk: kpiRenderExtension with its insertion and its format panel. */
export const kpiEditorExtension = { ...kpiRenderExtension, ui: [kpiUi] } satisfies EditorExtension;

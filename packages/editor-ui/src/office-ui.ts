// 参考実装のOffice向けUI。StandardEditor の組み込みではなく、利用者と同じ EditorUiExtension の口から登録する。
// ホストは uiExtensions に officeUi を渡す。登録しない StandardEditor は基本要素だけのUIになる。
import { createFrame, PRESET_NAMES, themedDeck } from "@ptica/core/app-api";
import { type ChartData, chartFromTsv, chartToTsv } from "@ptica/drawingml/chart";
import { addChart, CHART_ID, type ChartElement } from "@ptica/extension-chart";
import { createVennDiagram, readSmartArt, SMART_ART_ID } from "@ptica/extension-smartart";
import { CHART_KIND_OPTIONS, chartFields, chartWithData } from "./chart-fields.ts";
import { drawFreeform } from "./freeform-drawing.ts";
import { type EditorUiContext, type EditorUiExtension, PropertyFields } from "./index.ts";
import { smartArtFields } from "./smartart-fields.ts";

function chartData(parent: HTMLElement, el: ChartElement, ui: EditorUiContext): void {
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent, "データ");
  const input = doc.createElement("textarea");
  input.className = "pg-chart-data";
  input.setAttribute("aria-label", "グラフのデータ(TSV)");
  const description =
    el.data.kind === "bubble"
      ? "先頭は項目(XYZ)、1列目は項目名、その後は系列ごとのX・Y・大きさの3列です。"
      : el.data.kind === "scatter" && (el.data.xValues || el.data.series.some((series) => series.xValues))
        ? "先頭は項目(XY)、1列目は項目名、その後は系列ごとのX・Yの2列です。"
        : "1行目は系列名、1列目は項目名です。";
  const help = doc.createElement("p");
  help.className = "pg-field-help";
  help.textContent = `${description}表計算ソフトから貼り付けできます。Tabで列を区切り、Escの後のTabで次の欄へ移動します。`;
  help.id = `pg-chart-data-help-${crypto.randomUUID()}`;
  input.setAttribute("aria-describedby", help.id);
  input.title = help.textContent;
  input.value = chartToTsv(el.data);
  input.rows = 8;
  input.wrap = "off";
  let escaped = false;
  input.addEventListener("keydown", (event) => {
    if (event.key === "Escape") escaped = true;
    else if (event.key === "Tab" && !escaped && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      input.setRangeText("\t", input.selectionStart, input.selectionEnd, "end");
    } else escaped = false;
  });
  input.addEventListener("change", () =>
    ui.edit(() => {
      const chart = chartWithData(el.data, chartFromTsv(input.value, el.data.kind, el.data.title));
      return [{ type: "setCustomData", elementId: el.id, dataVersion: 1, data: chart }];
    }, "グラフの更新"),
  );
  fields.parent.append(input, help);
}

/** ネイティブグラフ（extension-chart）の挿入メニューと、スタイル・データの欄。 */
export const chartUi: EditorUiExtension = {
  id: CHART_ID,
  label: "グラフ",
  customElement: {
    version: 1,
    tabs: [
      { id: "style", label: "スタイル" },
      { id: "data", label: "データ" },
    ],
    properties(host, element, ui, tabs) {
      const el = element as ChartElement;
      chartFields(host, el, themedDeck(ui.canvas.editor.drawingDeck(), ui.canvas.state.slideId), (chart) =>
        ui.edit(() => [{ type: "setCustomData", elementId: el.id, dataVersion: 1, data: chart }], "グラフの更新"),
      );
      if (tabs.data) chartData(tabs.data, el, ui);
    },
  },
  toolbarMenus: [
    {
      label: "グラフ",
      icon: "chart",
      available: ({ canvas }) => !!canvas.editor.extensions.definition(CHART_ID),
      render(host, { canvas }) {
        const fields = new PropertyFields(host);
        fields.select(
          "chart",
          "グラフの種類",
          CHART_KIND_OPTIONS.map(([value, label]) => [value, value === "scatter" ? label : `${label}グラフ`] as const),
          "bar",
        );
        fields.button("グラフを挿入", () =>
          canvas.editStructure(
            () => {
              const { cx, cy } = canvas.editor.deck.slideSize;
              const slideId = canvas.state.slideId;
              if (slideId === null) throw new Error("この操作にはスライドが必要です");
              return addChart(
                canvas.editor.deck,
                slideId,
                `chart-${crypto.randomUUID()}`,
                createFrame(Math.round(cx * 0.1), Math.round(cy * 0.1), Math.round(cx * 0.8), Math.round(cy * 0.8)),
                chartFromTsv("項目\t系列 A\nA\t10\nB\t20\nC\t15", fields.value("chart") as ChartData["kind"], "グラフ"),
              );
            },
            { label: "グラフの挿入" },
          ),
        );
      },
    },
  ],
};

/** SmartArt の挿入と、項目（データ）の欄。項目の図形は SmartArt の定義が書式と配置を決める。 */
export const smartArtUi: EditorUiExtension = {
  id: SMART_ART_ID,
  label: "SmartArt",
  elementLabel: (element) => (element.type === "group" && readSmartArt(element) ? "SmartArt" : undefined),
  elementTabs: [
    {
      tab: { id: "data", label: "データ" },
      when: (element) => element.type === "group" && !!readSmartArt(element),
      render(host, element, ui) {
        if (element.type !== "group") return;
        smartArtFields(
          host,
          element,
          () => ui.canvas.editor.drawingDeck(),
          (run, label) => ui.edit(run, label),
          (id, tab) => ui.selectTab(id, tab),
        );
      },
    },
  ],
  elementScope(element, parent) {
    const art = parent?.type === "group" ? readSmartArt(parent) : undefined;
    if (!art || !parent) return undefined;
    const node = art.nodes.find((n) => n.shapeId === element.id || n.textId === element.id);
    return {
      header(host, ui) {
        const back = host.ownerDocument.createElement("button");
        back.type = "button";
        back.className = "pg-link-button";
        back.textContent = "SmartArtの項目に戻る";
        back.onclick = () => ui.selectTab(parent.id, "data");
        host.append(back);
      },
      ...(node && node.textId === element.id && { hideStyle: true }),
      // SmartArtの項目の配置はレイアウト定義に従う。
      ...(node && { hideArrange: true }),
    };
  },
  shapeMenu: [
    {
      label: "SmartArtのベン図を挿入",
      title: "3項目のベン図を挿入し、データ欄で項目と書式を編集します",
      available: ({ canvas }) => !!canvas.editor.extensions.groupDefinition(SMART_ART_ID),
      run({ canvas }) {
        const { cx, cy } = canvas.editor.deck.slideSize;
        const size = Math.round(Math.min(cx, cy) * 0.8);
        canvas.insertElement(
          createVennDiagram(
            `smartart-${crypto.randomUUID()}`,
            createFrame(Math.round((cx - size) / 2), Math.round((cy - size) / 2), size, size),
          ),
          "SmartArtのベン図を挿入",
        );
      },
    },
  ],
};

/** 自由曲線の作図と頂点の編集、Officeのプリセット図形。文書のモデルがOfficeの描画に対応するときだけ出す。 */
export const officeShapesUi: EditorUiExtension = {
  id: "ptica.office.shapes",
  label: "Officeの図形",
  shapeMenu: [
    {
      label: "自由曲線を描く",
      title: "クリックで点、ドラッグで曲線。Enterで確定、Escで取消",
      available: ({ canvas }) => canvas.editor.drawingProfile === "office",
      run: ({ canvas }) => canvas.startDrawing(drawFreeform, "自由曲線を作成中 · クリックで点、ドラッグで曲線 · Enterで確定、Escで取消"),
    },
  ],
  geometries: ({ canvas }) => (canvas.editor.drawingProfile === "office" ? PRESET_NAMES : []),
  elementTabs: [
    {
      tab: { id: "style", label: "スタイル" },
      when: (element) => element.type === "shape" && !!element.customGeometry,
      render(host, element, ui) {
        const fields = new PropertyFields(host, "自由曲線");
        const editing = () => {
          const { mode } = ui.canvas.state;
          return mode.kind === "vertices" && mode.elementId === element.id;
        };
        fields.button(editing() ? "頂点の編集を終了" : "頂点を編集", () => {
          if (editing()) ui.canvas.exitMode("vertices");
          else ui.canvas.startVertexEditing(element.id);
        });
      },
    },
  ],
};

/** 参考実装の Office 向けUIの一式。 */
export const officeUi: readonly EditorUiExtension[] = [chartUi, smartArtUi, officeShapesUi];

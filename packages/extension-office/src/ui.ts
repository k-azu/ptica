import { PRESET_NAMES } from "@ptica/core/app-api";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { chartEditorExtension } from "@ptica/extension-chart/ui";
import { smartArtEditorExtension } from "@ptica/extension-smartart/ui";
import { drawFreeform, freeformKeys } from "./freeform-drawing.ts";
import { officeRenderExtension } from "./renderer.ts";

/** 自由曲線の作図と頂点の編集、Officeのプリセット図形。文書のモデルがOfficeの描画に対応するときだけ出す。 */
const officeShapesUi: EditorUiExtension = {
  id: "ptica.office.shapes",
  label: "Officeの図形",
  shapeMenu: [
    {
      label: "自由曲線を描く",
      title: "クリックで点、ドラッグで曲線。Enterで確定、Escで取消",
      available: ({ canvas }) => canvas.editor.drawingCapabilities.geometries === "full",
      run: ({ canvas }) => canvas.startDrawing(drawFreeform, "自由曲線を描く：クリックで点、ドラッグで曲線、Enter で決める　Esc でやめる"),
    },
  ],
  keys: ({ canvas }) =>
    canvas.editor.drawingCapabilities.geometries === "full"
      ? [
          {
            title: "自由曲線を描くとき",
            rows: [
              { keys: freeformKeys.presses("finish"), action: "決める" },
              { keys: freeformKeys.presses("close"), action: "閉じた形で決める" },
              { keys: freeformKeys.presses("move"), action: "点を置く場所を動かす。Shift で 10 倍" },
              { keys: freeformKeys.presses("addPoint"), action: "点を足す" },
              { keys: freeformKeys.presses("removePoint"), action: "最後の点を消す" },
              { keys: freeformKeys.presses("cancel"), action: "やめる" },
            ],
          },
        ]
      : [],
  geometries: ({ canvas }) => (canvas.editor.drawingCapabilities.geometries === "full" ? PRESET_NAMES : []),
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

/**
 * The Office extension for createEditorSdk: officeRenderExtension with the parts of the standard UI for charts, SmartArt
 * and Office shapes. A host without it gets an editor of the basic elements.
 */
export const officeEditorExtension: typeof officeRenderExtension & Required<Pick<EditorExtension, "ui">> = {
  ...officeRenderExtension,
  ui: [...chartEditorExtension.ui, ...smartArtEditorExtension.ui, officeShapesUi],
};

import { insertionFrame } from "@ptica/core/app-api";
import type { EditorExtension, EditorUiExtension } from "@ptica/editor-ui";
import { createVennDiagram, readSmartArt, SMART_ART_ID, smartArtExtension } from "./index.ts";
import { smartArtFields } from "./smartart-fields.ts";

/** SmartArt の挿入と、項目（データ）の欄。項目の図形は SmartArt の定義が書式と配置を決める。 */
const smartArtUi: EditorUiExtension = {
  id: SMART_ART_ID,
  label: "SmartArt",
  elementLabel: (element) => (element.type === "group" && readSmartArt(element) ? "SmartArt" : undefined),
  bubble: (element, ui) =>
    element.type === "group" && readSmartArt(element)
      ? [{ id: "items", label: "項目を編集", icon: "edit", run: () => ui.selectTab(element.id, "data") }]
      : undefined,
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
        const frame = insertionFrame(canvas.editor.deck.slideSize, { aspectRatio: 1 });
        canvas.insertElement(createVennDiagram(`smartart-${crypto.randomUUID()}`, frame), "SmartArtのベン図を挿入");
      },
    },
  ],
};

/** The SmartArt extension for createEditorSdk: smartArtExtension with its shape menu item and its data tab. */
export const smartArtEditorExtension: typeof smartArtExtension & Required<Pick<EditorExtension, "ui">> = {
  ...smartArtExtension,
  ui: [smartArtUi],
};

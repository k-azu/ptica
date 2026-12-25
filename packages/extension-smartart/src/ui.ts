import { points } from "@ptica/core/app-api";
import type { EditorExtension, EditorUiExtension } from "@ptica/editor-ui";
import { createVennDiagram, readSmartArt, SMART_ART_ID, smartArtExtension } from "./index.ts";
import { smartArtFields } from "./smartart-fields.ts";

/** The Venn diagram that the toolbar inserts, and the list of its items in the format panel. */
const smartArtUi: EditorUiExtension = {
  id: SMART_ART_ID,
  label: "SmartArt",
  elementLabel: (element) => (element.type === "group" && readSmartArt(element) ? "SmartArt" : undefined),
  bubble: (element, ui) =>
    element.type === "group" && readSmartArt(element)
      ? [{ id: "items", label: "項目を編集", icon: "edit", run: () => ui.showSection(element.id, "smartart") }]
      : undefined,
  sections(element, ui) {
    const art = element.type === "group" ? readSmartArt(element) : undefined;
    if (!art || element.type !== "group") return undefined;
    return [
      {
        id: "smartart",
        title: `項目 ${art.nodes.length}`,
        open: true,
        render: (host) =>
          smartArtFields(
            host,
            element,
            () => ui.canvas.editor.drawingDeck(),
            (run, label) => ui.edit(run, label),
            (id, section) => ui.showSection(id, section),
          ),
      },
    ];
  },
  hiddenSections(element, parent) {
    // The list of the items stands in for that of the shapes.
    if (element.type === "group" && readSmartArt(element)) return ["children"];
    const art = parent?.type === "group" ? readSmartArt(parent) : undefined;
    const node = art?.nodes.find(({ shapeId, textId }) => shapeId === element.id || textId === element.id);
    if (!node) return undefined;
    // The layout places the items. The text of an item is a box of its own above the shape, which has the fill.
    return ["arrange", ...(node.textId === element.id && node.shapeId !== element.id ? ["fill", "line", "line-ends", "shape"] : [])];
  },
  insert: {
    label: "SmartArt のベン図",
    available: ({ canvas }) => !!canvas.editor.extensions.groupDefinition(SMART_ART_ID),
    run: ({ canvas }) =>
      canvas.place({
        kind: "element",
        create: createVennDiagram,
        size: { aspectRatio: 1, defaultWidth: points(288) },
        keepsRatio: true,
        name: "SmartArt のベン図",
      }),
  },
};

/** The SmartArt extension for createEditorSdk: smartArtExtension with its insertion and its format panel. */
export const smartArtEditorExtension: typeof smartArtExtension & Required<Pick<EditorExtension, "ui">> = {
  ...smartArtExtension,
  ui: [smartArtUi],
};

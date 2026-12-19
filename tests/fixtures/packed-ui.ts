// Use the packed UI packages as a host does: load every entry, resolve the style sheets, and type-check two mounts and
// a host's use of the canvas. Those need a browser document, so this script type-checks them without calling them.
import assert from "node:assert/strict";
import { statSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { type CanvasState, createDocumentEditor, SlideCanvas } from "@ptica/canvas";
import type { Deck } from "@ptica/core";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { barChartRenderExtension } from "@ptica/extension-bar-chart/renderer";
import { barChartEditorExtension } from "@ptica/extension-bar-chart/ui";
import { chartRenderExtension } from "@ptica/extension-chart/renderer";
import { chartEditorExtension } from "@ptica/extension-chart/ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { smartArtEditorExtension } from "@ptica/extension-smartart/ui";
import { vegaLiteRenderExtension } from "@ptica/extension-vega-lite/renderer";
import { vegaLiteEditorExtension } from "@ptica/extension-vega-lite/ui";
import { DragSession } from "@ptica/interaction";
import { renderSlide } from "@ptica/renderer";
import { TextEditing } from "@ptica/text-editor";

/** The standard editor with the Office extension, as the playground mounts it. */
export function mountEditor(root: HTMLElement, deck: Deck): StandardEditor {
  return new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
}

/** The canvas alone, for a host that brings its own panels. */
export function mountCanvas(root: HTMLElement, deck: Deck): SlideCanvas {
  return new SlideCanvas(root, { editor: createDocumentEditor(deck, { document: root.ownerDocument }) });
}

/**
 * A host's panel on the canvas: it reads the one state value, skips a state it has shown, and reaches features through
 * the facets. images is a facet and startEditing takes its options as an object, so a host written for the canvas
 * with the old members would break here at type checking rather than at run time.
 */
export function followCanvas(canvas: SlideCanvas, show: (text: string) => void): () => void {
  let shown: CanvasState | undefined;
  return canvas.subscribe(({ state }) => {
    if (state === shown) return;
    shown = state;
    const mode = state.mode.kind === "text" ? `${state.mode.elementId}:${state.mode.selection.focus}` : state.mode.kind;
    show(`${state.slideId ?? "-"} ${state.selection.join(",")} ${mode} ${state.view.zoom} ${Object.keys(canvas.images.store).length}`);
  });
}

/** A host's button that edits the text of the selected element, with the caret at a point. */
export function editSelected(canvas: SlideCanvas, point: { x: number; y: number }): void {
  const [id] = canvas.state.selection;
  if (id) canvas.startEditing(id, { point });
}

for (const value of [SlideCanvas, createDocumentEditor, StandardEditor, renderSlide, DragSession, TextEditing])
  assert.equal(typeof value, "function");
// Each ./renderer bundle carries the renderer of its custom element.
for (const bundle of [chartRenderExtension, barChartRenderExtension, vegaLiteRenderExtension])
  assert.equal(bundle.renderers.get(bundle.id)?.id, bundle.id);
// The Office bundle carries the UI of the chart and SmartArt bundles, and the SDK checks their elements without a page.
assert.equal(createEditorSdk(officeEditorExtension).ui.length, chartEditorExtension.ui.length + smartArtEditorExtension.ui.length + 1);
assert.equal(createEditorSdk(officeEditorExtension, barChartEditorExtension, vegaLiteEditorExtension).ui.length, 5);
// A host links or bundles these style sheets through the package's exports.
for (const sheet of ["@ptica/canvas/canvas.css", "@ptica/editor-ui/style.css"])
  assert.ok(statSync(fileURLToPath(import.meta.resolve(sheet))).size > 0, `${sheet} is empty`);

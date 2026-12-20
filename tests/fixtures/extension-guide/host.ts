// The host code of docs/extensions.md. The guide imports the extension by its package name, @acme/ptica-progress.
import { createDocumentEditor, SlideCanvas } from "@ptica/canvas";
import { createEmptyDeck, createFrame, createSlide, type Deck, Editor } from "@ptica/core";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import type { SlideView } from "@ptica/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";
import { PROGRESS_ID, progressExtension } from "./index.ts";
import { progressRenderExtension } from "./renderer.ts";
import { progressEditorExtension } from "./ui.ts";

/** A server without a DOM adds a progress bar, edits it with the extension's command, and writes a PPTX. */
export async function exportProgress(): Promise<Uint8Array> {
  const sdk = createSlideSdk(progressExtension);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"));
  const editor = sdk.createEditor(deck);
  const data = { label: "Migration", percent: 40, color: "2563EB" };
  const element = sdk.extensions.createElement(PROGRESS_ID, "p1", data, createFrame(914400, 914400, 4572000, 1143000));
  editor.transact({ operations: [{ type: "insertElement", slideId: "s1", parentId: null, index: 0, element }] });
  editor.transact({ operations: editor.command("acme.progress.update", { elementId: "p1", data: { ...data, percent: 75 } }) });
  const { data: pptx } = await sdk.exportPptx(editor.deck);
  return pptx;
}

/** A page draws one slide without an editor, such as a thumbnail, and calls dispose on the view when it removes the slide. */
export function drawSlide(deck: Deck, slideId: string): SlideView {
  return createRenderSdk(progressRenderExtension).renderSlide(deck, slideId);
}

/** A page shows the standard editor with the progress bar's button, format panel, and keys. */
export function mountEditor(root: HTMLElement, deck: Deck): StandardEditor {
  return new StandardEditor(root, { sdk: createEditorSdk(progressEditorExtension), deck });
}

/** A page shows the canvas alone and brings its own controls. */
export function mountCanvas(root: HTMLElement, deck: Deck): SlideCanvas {
  const sdk = createEditorSdk(progressEditorExtension);
  const editor = createDocumentEditor(deck, {
    document: root.ownerDocument,
    extensions: sdk.extensions,
    createEditor: (document, options) => new Editor(document, sdk.editorOptions(options)),
  });
  return new SlideCanvas(root, { ...sdk.canvasOptions(), editor });
}

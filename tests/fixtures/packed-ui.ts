// Use the packed UI packages as a host does: load every entry, resolve the style sheets, and type-check two mounts.
// The mounts need a browser document, so this script type-checks them without calling them.
import assert from "node:assert/strict";
import { statSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { createDocumentEditor, SlideCanvas } from "@ptica/canvas";
import type { Deck } from "@ptica/core";
import { StandardEditor } from "@ptica/editor-ui";
import { officeUi } from "@ptica/editor-ui/office";
import { officeExtension } from "@ptica/extension-office";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";

/** The standard editor with the Office extension, as the playground mounts it. */
export function mountEditor(root: HTMLElement, deck: Deck): StandardEditor {
  return new StandardEditor(root, {
    deck,
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    uiExtensions: officeUi,
  });
}

/** The canvas alone, for a host that brings its own panels. */
export function mountCanvas(root: HTMLElement, deck: Deck): SlideCanvas {
  return new SlideCanvas(root, { editor: createDocumentEditor(deck, { document: root.ownerDocument }) });
}

for (const value of [SlideCanvas, createDocumentEditor, StandardEditor]) assert.equal(typeof value, "function");
assert.ok(officeUi.length > 0);
// A host links or bundles these style sheets through the package's exports.
for (const sheet of ["@ptica/canvas/canvas.css", "@ptica/editor-ui/style.css"])
  assert.ok(statSync(fileURLToPath(import.meta.resolve(sheet))).size > 0, `${sheet} is empty`);

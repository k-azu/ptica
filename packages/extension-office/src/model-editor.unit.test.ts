import { expect, it } from "vitest";
import { Editor as ExtensionEditor, ExtensionRegistry } from "./app-api.ts";
import { createEmptyDeck, Editor } from "./model.ts";

// Like @ptica/core, the application entry for Office documents takes no extensions or drawing in its editor options.
// The editor of @ptica/extension-office/app-api, for extensions, still does. The type check of the tests enforces the
// expected errors.
it("takes extensions only in the editor of the extension entry", async () => {
  const extensions = new ExtensionRegistry();
  // @ts-expect-error extensions are set up by createSlideSdk.
  const editor = new Editor(createEmptyDeck(), { extensions });
  expect(editor).toBeInstanceOf(ExtensionEditor);
  expect(editor.drawingCapabilities).toEqual({ gradients: "full", geometries: "full" });
  expect(new ExtensionEditor(createEmptyDeck(), { extensions }).extensions).toBe(extensions);
  const created: Editor = await Editor.create(createEmptyDeck(), {
    yieldControl: async () => {},
    // @ts-expect-error the same options as the constructor.
    extensions,
  });
  expect(created).toBeInstanceOf(Editor);
});

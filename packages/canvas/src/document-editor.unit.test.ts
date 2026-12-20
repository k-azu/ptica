import { createEmptyDeck, Editor } from "@ptica/core";
import { ExtensionRegistry } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import { createDocumentEditor } from "./document-editor.ts";

// A host that uses extensions passes createEditor, which creates its Editor with the SDK's editorOptions: they set the
// extensions together with their drawing. The type check of the tests enforces the expected error.
it("takes no extensions in the options, which an Editor would get without their drawing", () => {
  const extensions = new ExtensionRegistry();
  const document = {} as Document;
  // @ts-expect-error the extensions come from the SDK through createEditor.
  expect(createDocumentEditor(createEmptyDeck(), { document, extensions })).toBeInstanceOf(Editor);
});

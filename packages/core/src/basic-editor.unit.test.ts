import { expect, it } from "vitest";
import { type EditorDrawing, ExtensionRegistry } from "./app-api.ts";
import { createEmptyDeck, Editor } from "./basic.ts";

// The editor of the application entry takes no extensions or drawing: a host that uses extensions creates its editors
// with createSlideSdk. The type check of the tests enforces the expected errors.
it("takes no extensions or drawing in the options of the basic editor", async () => {
  const extensions = new ExtensionRegistry();
  const drawing = undefined as unknown as EditorDrawing;
  // @ts-expect-error extensions are set up by createSlideSdk.
  expect(new Editor(createEmptyDeck(), { extensions })).toBeInstanceOf(Editor);
  // @ts-expect-error the drawing comes from the extensions too.
  expect(new Editor(createEmptyDeck(), { drawing })).toBeInstanceOf(Editor);
  const created: Editor = await Editor.create(createEmptyDeck(), {
    yieldControl: async () => {},
    historyLimit: 10,
    // @ts-expect-error the same options as the constructor.
    extensions,
  });
  expect(created).toBeInstanceOf(Editor);
});

// The content of a new project document, shared by the extension and the MCP usability evaluation. Uses no DOM or Node.js.
import { addSlide, createDeck, createEmptyDeck, type Deck, Editor } from "@ptica/extension-office/model";

/** standard: the standard master, six layouts and one blank slide. empty: only the theme, without masters, layouts or slides. */
export type DocumentTemplate = "standard" | "empty";

export function templateDeck(template: DocumentTemplate): Deck {
  if (template === "empty") return createEmptyDeck();
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "slide-1") });
  return editor.deck;
}

import { type Deck as BasicDeck, Editor as BasicEditor } from "@ptica/core";
import type { Deck, Editor, EditorOptions } from "@ptica/core/app-api";
import { deriveTextLayout } from "@ptica/renderer/adapter";

export interface DocumentEditorOptions<D extends Deck = Deck> {
  /** The browser document that measures text. */
  document: Document;
  /**
   * Creates the Editor, for a host that uses extensions, which passes `sdk.createEditor`, or that has its own Editor class.
   * It receives the document given to createDocumentEditor. Pass the given deriveOperations on to the Editor, so that
   * automatic heights join the same undo step.
   */
  createEditor?: (deck: D, options: EditorOptions) => Editor;
}

/** 文字の実測による枠の自動調整をつないだEditorを作る。画面のないホストはEditorを直接使う。 */
export function createDocumentEditor(deck: BasicDeck, options: DocumentEditorOptions & { createEditor?: never }): BasicEditor;
export function createDocumentEditor<D extends Deck>(deck: D, options: DocumentEditorOptions<D>): Editor;
export function createDocumentEditor(deck: Deck, options: DocumentEditorOptions): Editor {
  const editorOptions: EditorOptions = {
    deriveOperations: (next, changes, previous) => deriveTextLayout(next, changes, { document: options.document, previous }),
  };
  return options.createEditor?.(deck, editorOptions) ?? new BasicEditor(deck as BasicDeck, editorOptions);
}

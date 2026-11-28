import { type Deck as BasicDeck, Editor as BasicEditor } from "@ptica/core";
import type { Deck, Editor, EditorOptions, ExtensionRegistry } from "@ptica/core/engine";
import { deriveTextLayout } from "@ptica/renderer/adapter";

export interface DocumentEditorOptions {
  /** 文字の実測に使うブラウザの文書。 */
  document: Document;
  extensions?: ExtensionRegistry;
  /** ホストのEditorを使うときに指定する。渡されたderiveOperationsをつなぐと、自動の高さも同じUndo単位になる。 */
  createEditor?: (deck: Deck, options: EditorOptions) => Editor;
}

/** 文字の実測による枠の自動調整をつないだEditorを作る。画面のないホストはEditorを直接使う。 */
export function createDocumentEditor(deck: BasicDeck, options: DocumentEditorOptions & { createEditor?: never }): BasicEditor;
export function createDocumentEditor(deck: Deck, options: DocumentEditorOptions): Editor;
export function createDocumentEditor(deck: Deck, options: DocumentEditorOptions): Editor {
  const editorOptions: EditorOptions = {
    ...(options.extensions ? { extensions: options.extensions } : {}),
    deriveOperations: (next, changes, previous) => deriveTextLayout(next, changes, { document: options.document, previous }),
  };
  return options.createEditor?.(deck, editorOptions) ?? new BasicEditor(deck as BasicDeck, editorOptions);
}

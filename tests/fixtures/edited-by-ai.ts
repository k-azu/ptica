// The standard editor with an agent connected to it, as a host connects one: the tools write into the editor's document,
// and the editor follows their changes.
import { Editor } from "@ptica/core";
import { type EditorChangeEvent, StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import { type ChangeEntry, createDeckTools, type DeckTools } from "@ptica/llm-tools";
import { toolValue } from "./tool-results.ts";

export interface EditedByAi {
  ui: StandardEditor;
  tools: DeckTools;
  /** An agent's write, which the editor shows by the time this ends. Returns the ID of the change. */
  write(
    edits: readonly unknown[],
    about?: Partial<Pick<ChangeEntry, "title" | "request" | "summary">> & { changeId?: string },
  ): Promise<string>;
  /** Waits until the editor shows what the last action changed. */
  settle(): Promise<void>;
}

export function editedByAi(root: HTMLElement, deck: StandardEditorOptions["deck"]): EditedByAi {
  let tools!: DeckTools;
  const listeners = new Set<(event: EditorChangeEvent) => void>();
  const ui = new StandardEditor(root, {
    deck,
    createEditor: (document, options) => {
      const editor = new Editor(document, options);
      tools = createDeckTools(editor);
      tools.changes.subscribe((event) => {
        for (const listener of listeners) listener(event);
      });
      return editor;
    },
  });
  ui.followChanges({
    subscribe: (listener) => {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    list: () => tools.changes.list(),
    compare: (id) => tools.changes.compare(id),
    undoLatest: (version) => {
      const { canvas } = ui;
      if (canvas.editor.version !== version || !canvas.canExecute("undo")) return false;
      canvas.undo();
      return canvas.editor.version !== version;
    },
  });
  const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
  return {
    ui,
    get tools() {
      return tools;
    },
    async write(edits, about = {}) {
      // The agent reads everything first, since the person can have changed any of it.
      tools.execute("read_deck", { includeDesigns: true });
      for (const { id } of ui.canvas.editor.deck.slides) tools.execute("read_deck", { slideId: id });
      const { changeId } = toolValue(tools.execute("edit_deck", { baseVersion: ui.canvas.editor.version, title: "変更", ...about, edits }));
      await settle();
      return changeId;
    },
    settle,
  };
}

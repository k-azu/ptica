import { whenPersonIdle } from "@ptica/canvas";
import { type Deck, Editor } from "@ptica/core";
import { createEditorSdk, StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { type ChangeLogEvent, createDeckTools, DeckToolError, type DeckTools, type ToolResult } from "@ptica/llm-tools";

export type PlaygroundOptions = StandardEditorOptions;
/** The standard UI with an agent connected by the app. It is built from the public API alone, as a host builds it. */
export type Playground = StandardEditor & {
  /** The tools of the document that is open, with the changes that agents made to it. Another document gets its own. */
  readonly tools: DeckTools;
  /** Calls a tool for an agent. A write waits until the person neither composes text nor drags. */
  callTool(name: string, input: unknown): Promise<ToolResult>;
  /** Tells when an agent changes the document that is open, and when what is left of its changes may have moved. */
  subscribeChanges(listener: (event: ChangeLogEvent) => void): () => void;
};

export function createPlayground(root: HTMLElement, options: PlaygroundOptions): Playground {
  let tools: DeckTools;
  let unfollow = () => {};
  const listeners = new Set<(event: ChangeLogEvent) => void>();
  const tell = (event: ChangeLogEvent) => {
    for (const listener of [...listeners]) listener(event);
  };
  const editor = new StandardEditor(root, {
    ...options,
    // The Office UI is registered like the extensions of a host: as a bundle of the SDK. A host SDK includes it too.
    sdk: options.sdk ?? createEditorSdk(officeEditorExtension),
    // The tools work on the Editor that StandardEditor creates with the SDK's configuration for each document it opens.
    createEditor: (deck: Deck, editorOptions) => {
      const created = options.createEditor?.(deck, editorOptions) ?? new Editor(deck, editorOptions);
      tools = createDeckTools(created, { measureText: (view, body, width) => editor.canvas.measureText(view, body, width) });
      unfollow();
      unfollow = tools.changes.subscribe(tell);
      return created;
    },
  });
  const callTool: Playground["callTool"] = (name, input) => {
    const own = tools;
    return own.executeAsync(name, input, {
      settle: async () => {
        if (!(await whenPersonIdle({ busy: () => editor.personBusy })))
          throw new DeckToolError({
            error: "The user is composing text or dragging in the editor. Wait a moment and retry.",
            code: "editor-busy",
          });
        if (own !== tools)
          throw new DeckToolError({ error: "The user opened another document. Read it with read_deck.", code: "base-unavailable" });
      },
    });
  };
  const subscribeChanges: Playground["subscribeChanges"] = (listener) => {
    listeners.add(listener);
    return () => listeners.delete(listener);
  };
  return Object.defineProperty(Object.assign(editor, { callTool, subscribeChanges }), "tools", { get: () => tools }) as Playground;
}

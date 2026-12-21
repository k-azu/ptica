import type { Deck } from "@ptica/core";
import { createEditorSdk, StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { createProposalSession, type ProposalSession } from "@ptica/llm-tools";

export type PlaygroundOptions = StandardEditorOptions;
/** 標準UIに、LLMの提案をアプリ側でつないだもの。SDKの利用者と同じ公開APIだけで組み立てる。 */
export type Playground = StandardEditor & { readonly proposals: ProposalSession<Deck> };

export function createPlayground(root: HTMLElement, options: PlaygroundOptions): Playground {
  // 提案のtoolは、StandardEditor が SDK の構成で作る Editor へつなぐ。
  const proposals = createProposalSession(options.createEditor ? { createEditor: options.createEditor } : {});
  const editor = new StandardEditor(root, {
    ...options,
    // The Office UI is registered like the extensions of a host: as a bundle of the SDK. A host SDK includes it too.
    sdk: options.sdk ?? createEditorSdk(officeEditorExtension),
    createEditor: proposals.createEditor,
  });
  // The editor reviews a proposal in place of the canvas, so the session never previews one on the canvas. It still
  // measures text for the tools and reports why an accept failed.
  proposals.attach({
    previewId: null,
    showProposal: () => false,
    measureText: (deck, body, width) => editor.canvas.measureText(deck, body, width),
    setStatus: (text, error) => editor.canvas.setStatus(text, error),
  });
  return Object.assign(editor, { proposals });
}

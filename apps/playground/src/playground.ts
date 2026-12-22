import type { Deck } from "@ptica/core";
import { createEditorSdk, StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { createProposalSession, type ProposalSession } from "@ptica/llm-tools";

export type PlaygroundOptions = StandardEditorOptions;
/** The standard UI with the LLM's proposals connected by the app. It is built from the public API alone, as a host builds it. */
export type Playground = StandardEditor & { readonly proposals: ProposalSession<Deck> };

export function createPlayground(root: HTMLElement, options: PlaygroundOptions): Playground {
  // The proposal tools connect to the Editor that StandardEditor creates with the SDK's configuration.
  const proposals = createProposalSession(options.createEditor ? { createEditor: options.createEditor } : {});
  const editor = new StandardEditor(root, {
    ...options,
    // The Office UI is registered like the extensions of a host: as a bundle of the SDK. A host SDK includes it too.
    sdk: options.sdk ?? createEditorSdk(officeEditorExtension),
    createEditor: proposals.createEditor,
  });
  // The editor reviews a proposal in place of the canvas, so the session never previews one on the canvas. It still
  // measures text for the tools. Why an accept failed is the store's English, so the review and the notices say it
  // in the editor's words instead of the status bar.
  proposals.attach({
    previewId: null,
    showProposal: () => false,
    measureText: (deck, body, width) => editor.canvas.measureText(deck, body, width),
  });
  return Object.assign(editor, { proposals });
}

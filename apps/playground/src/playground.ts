import type { Deck } from "@ptica/core";
import { StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import { officeUi } from "@ptica/editor-ui/office";
import { officeExtension } from "@ptica/extension-office";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createProposalSession, type ProposalSession } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";

export type PlaygroundOptions = StandardEditorOptions;
/** 標準UIに、LLMの提案をアプリ側でつないだもの。SDKの利用者と同じ公開APIだけで組み立てる。 */
export type Playground = StandardEditor & { readonly proposals: ProposalSession<Deck> };

export function createPlayground(root: HTMLElement, options: PlaygroundOptions): Playground {
  // 提案のtoolは、StandardEditor が SDK の構成で作る Editor へつなぐ。
  const proposals = createProposalSession(options.createEditor ? { createEditor: options.createEditor } : {});
  const editor = new StandardEditor(root, {
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    ...options,
    // Office向けのUIも、利用者の拡張と同じ口から登録する。
    uiExtensions: [...officeUi, ...(options.uiExtensions ?? [])],
    createEditor: proposals.createEditor,
  });
  proposals.attach(editor.canvas);
  return Object.assign(editor, { proposals });
}

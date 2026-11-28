// 提案の流れをアプリの画面へつなぐ。画面なしでも使える。Canvasの型には依存しない。

import type { Deck, Editor, EditorOptions, Proposal, TextBody, TextExtent } from "@ptica/core/engine";
import { Editor as BasicEditor } from "@ptica/core/engine";
import { createDeckTools, type DeckTools, type DeckToolsOptions } from "./tools.ts";

/** 提案を表示する画面。SlideCanvasはそのまま渡せる。 */
export interface ProposalView {
  /** 表示中の提案のID。 */
  readonly previewId: string | null;
  showProposal(proposal: { id: string; label: string; proposal: Proposal } | null): void;
  /** 省略すると文字の実測なしで配置する。 */
  measureText?(deck: Deck, body: TextBody, width: number): TextExtent;
  /** 確定に失敗した理由を示す。 */
  setStatus?(text: string, error?: boolean): void;
}

export interface ProposalSession {
  /** 使っているEditorのtool。Editorを作り直すとtoolも作り直し、未承認の提案は破棄する。 */
  readonly tools: DeckTools;
  /** Editorを作り、toolをつなぐ。文書を入れ替えるときもここを通す。 */
  readonly createEditor: (deck: Deck, options?: EditorOptions) => Editor;
  /** 画面をつなぐ。提案ができたら差分を表示する。 */
  attach(view: ProposalView): void;
  preview(id: string | null): void;
  accept(id: string): ReturnType<DeckTools["accept"]>;
  reject(id: string): void;
}

export interface ProposalSessionOptions extends Omit<DeckToolsOptions, "measureText" | "onProposal" | "onProposalClosed"> {
  /** ホストのEditorを使うときに指定する。 */
  createEditor?: (deck: Deck, options: EditorOptions) => Editor;
}

/**
 * 画面ありの例: `createDocumentEditor(deck, { document, createEditor: session.createEditor })`でEditorを作り、
 * Canvasの生成後に`session.attach(canvas)`を呼ぶ。画面なしなら`session.createEditor(deck)`だけでよい。
 */
export function createProposalSession(options: ProposalSessionOptions = {}): ProposalSession {
  const { createEditor: createHostEditor, ...toolOptions } = options;
  let view: ProposalView | undefined;
  let tools: DeckTools | undefined;
  const requireTools = (): DeckTools => {
    if (!tools) throw new Error("Create the editor with createEditor.");
    return tools;
  };
  return {
    get tools() {
      return requireTools();
    },
    createEditor(deck, editorOptions = {}) {
      const editor = createHostEditor?.(deck, editorOptions) ?? new BasicEditor(deck, editorOptions);
      tools = createDeckTools(editor, {
        ...toolOptions,
        // 計測できる画面をつないだ後だけ実測する。なければ自動高さをエラーとして返す。
        get measureText() {
          return view?.measureText?.bind(view);
        },
        onProposal: (pending) => view?.showProposal(pending),
        onProposalClosed: (id) => {
          if (view?.previewId === id) view.showProposal(null);
        },
      } as DeckToolsOptions);
      return editor;
    },
    attach(target) {
      view = target;
    },
    preview(id) {
      const pending =
        id === null
          ? undefined
          : requireTools()
              .pending()
              .find((p) => p.id === id);
      view?.showProposal(pending ?? null);
    },
    accept(id) {
      const result = requireTools().accept(id);
      if (view?.previewId === id) view.showProposal(null);
      if (!result.ok) view?.setStatus?.(`Cannot apply the proposal: ${result.errors.map((e) => e.message).join(" / ")}`, true);
      return result;
    },
    reject(id) {
      requireTools().reject(id);
    },
  };
}

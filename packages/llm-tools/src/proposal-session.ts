// 提案の流れをアプリの画面へつなぐ。画面なしでも使える。Canvasの型には依存しない。

import type { Deck, Editor, EditorOptions, Proposal, TextBody, TextExtent } from "@ptica/core/app-api";
import { Editor as BasicEditor } from "@ptica/core/app-api";
import { type ClosedProposalStatus, createDeckTools, type DeckTools, type DeckToolsOptions, type PendingProposal } from "./tools.ts";

/** 提案を表示する画面。SlideCanvasはそのまま渡せる。 */
export interface ProposalView {
  /** 表示中の提案のID。 */
  readonly previewId: string | null;
  /**
   * Shows a proposal in place of the document, or with null closes the one shown. With whenIdle the view shows it only
   * while the person is doing nothing else. With stay, closing keeps the shown slide, as after accepting. Returns false
   * when the view did not show the proposal. Showing the same id again shows it on a newer version in place.
   */
  showProposal(
    proposal: { id: string; label: string; proposal: Proposal } | null,
    options?: { whenIdle?: boolean; stay?: boolean },
  ): boolean;
  /** 省略すると文字の実測なしで配置する。 */
  measureText?(deck: Deck, body: TextBody, width: number): TextExtent;
  /** 確定に失敗した理由を示す。 */
  setStatus?(text: string, error?: boolean): void;
}

/** A proposal that arrived and whether the view showed it, or a proposal that left the pending ones and why. */
export type ProposalSessionEvent =
  | { kind: "proposal"; id: string; label: string; shown: boolean }
  | { kind: "closed"; id: string; status: ClosedProposalStatus };

export interface ProposalSession<D extends Deck = Deck> {
  /** 使っているEditorのtool。Editorを作り直すとtoolも作り直し、未承認の提案は破棄する。 */
  readonly tools: DeckTools;
  /** Editorを作り、toolをつなぐ。文書を入れ替えるときもここを通す。 */
  readonly createEditor: (deck: D, options?: EditorOptions) => Editor;
  /**
   * 画面をつなぐ。A new proposal shows while the person is doing nothing else, and otherwise waits with the pending
   * ones. A proposal that is shown follows the document: it shows on each new version, and closes with the reason when
   * it no longer applies.
   */
  attach(view: ProposalView): void;
  /**
   * Shows a pending proposal on the current version of the document, or with null closes the one shown. Returns false
   * and shows nothing when the proposal is not pending, no longer applies (see `tools.proposalStatus`) or the view
   * refuses it.
   */
  preview(id: string | null): boolean;
  /** Accepts a proposal. The view stays on the slide it shows. When accepting fails, the view tells why. */
  accept(id: string): ReturnType<DeckTools["accept"]>;
  reject(id: string): void;
  /** Tells about proposals that arrive and leave, so that a list of them can follow, also when none is shown. */
  subscribe(listener: (event: ProposalSessionEvent) => void): () => void;
}

export interface ProposalSessionOptions<D extends Deck = Deck>
  extends Omit<DeckToolsOptions, "measureText" | "onProposal" | "onProposalClosed"> {
  /** The host's Editor, if it uses its own. It receives the documents given to the session's createEditor. */
  createEditor?: (deck: D, options: EditorOptions) => Editor;
}

/**
 * 画面ありの例: `createDocumentEditor(deck, { document, createEditor: session.createEditor })`でEditorを作り、
 * Canvasの生成後に`session.attach(canvas)`を呼ぶ。画面なしなら`session.createEditor(deck)`だけでよい。
 */
export function createProposalSession<D extends Deck = Deck>(options: ProposalSessionOptions<D> = {}): ProposalSession<D> {
  const { createEditor: createHostEditor, ...toolOptions } = options;
  let view: ProposalView | undefined;
  let tools: DeckTools | undefined;
  let disconnect: (() => void) | undefined;
  /** The revision that replaces the shown proposal. It shows in its place. */
  let following: string | undefined;
  const listeners = new Set<(event: ProposalSessionEvent) => void>();
  const emit = (event: ProposalSessionEvent) => {
    for (const listener of [...listeners]) if (listeners.has(listener)) listener(event);
  };
  const requireTools = (): DeckTools => {
    if (!tools) throw new Error("Create the editor with createEditor.");
    return tools;
  };
  /** A pending proposal rebased on the current version, or undefined when it is not pending or no longer applies. */
  const rebased = (own: DeckTools, id: string): PendingProposal | undefined => {
    const pending = own.pending().find((p) => p.id === id);
    if (!pending) return undefined;
    const proposal = own.proposal(id);
    return proposal.preview && !proposal.errors.length && !proposal.conflicts.length ? { ...pending, proposal } : undefined;
  };
  /** Shows the shown proposal on the current version, or closes it and tells why when it no longer applies. */
  const refresh = (own: DeckTools, report: boolean) => {
    const id = view?.previewId;
    if (tools !== own || !view || !id || !own.pending().some((p) => p.id === id)) return;
    const next = rebased(own, id);
    if (next && view.showProposal(next) !== false) return;
    view.showProposal(null);
    const status = own.proposalStatus(id);
    if (report && status.status === "conflicted")
      view.setStatus?.(`The proposal no longer applies: ${status.conflicts.map((c) => c.message).join(" / ")}`, true);
  };
  return {
    get tools() {
      return requireTools();
    },
    createEditor(deck, editorOptions = {}) {
      const editor = createHostEditor?.(deck, editorOptions) ?? new BasicEditor(deck, editorOptions);
      disconnect?.();
      following = undefined;
      const own: DeckTools = createDeckTools(editor, {
        ...toolOptions,
        // 計測できる画面をつないだ後だけ実測する。なければ自動高さをエラーとして返す。
        get measureText() {
          return view?.measureText?.bind(view);
        },
        // The tools of an earlier editor may still report their proposals. They no longer belong to the view.
        onProposal: (pending) => {
          if (tools !== own) return;
          const revision = following === pending.id;
          following = undefined;
          let shown = false;
          if (view) {
            // A revision of the shown proposal takes its place. Any other proposal waits until the person is idle.
            shown = view.showProposal(pending, revision ? {} : { whenIdle: true }) !== false;
            if (revision && !shown) view.showProposal(null);
          }
          emit({ kind: "proposal", id: pending.id, label: pending.label, shown });
        },
        onProposalClosed: (id, status) => {
          if (tools !== own) return;
          if (view?.previewId === id) {
            if (status.status === "replaced") following = status.replacedBy;
            else view.showProposal(null, { stay: status.status === "accepted" });
          }
          emit({ kind: "closed", id, status });
        },
      } as DeckToolsOptions);
      tools = own;
      // Accepting changes the document before the tools close the proposal. Look at the shown proposal after the change
      // and what follows it have run, before the browser draws.
      let scheduled = false;
      disconnect = editor.subscribe(() => {
        if (scheduled) return;
        scheduled = true;
        void Promise.resolve().then(() => {
          scheduled = false;
          refresh(own, true);
        });
      });
      return editor;
    },
    attach(target) {
      view = target;
    },
    preview(id) {
      const own = requireTools();
      if (!view) return false;
      if (id === null) return view.showProposal(null) !== false;
      const next = rebased(own, id);
      return next ? view.showProposal(next) !== false : false;
    },
    accept(id) {
      const own = requireTools();
      const result = own.accept(id);
      if (!result.ok) {
        view?.setStatus?.(`Cannot apply the proposal: ${result.errors.map((e) => e.message).join(" / ")}`, true);
        // The proposal stays pending. Show it on the current version, or close it when it no longer applies.
        if (view?.previewId === id) refresh(own, false);
      }
      return result;
    },
    reject(id) {
      requireTools().reject(id);
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
}

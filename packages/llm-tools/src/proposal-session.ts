// Connects the flow of proposals to an app's view. It also works without a view, and does not depend on the canvas types.

import type { Deck, Editor, EditorOptions, Proposal, TextBody, TextExtent } from "@ptica/core/app-api";
import { Editor as BasicEditor, OperationError } from "@ptica/core/app-api";
import type { AcceptSelection, ClosedProposalStatus, PendingProposal } from "./proposal-store.ts";
import { createDeckTools, type DeckTools, type DeckToolsOptions } from "./tools.ts";

/** A view that shows proposals. A SlideCanvas can be passed as it is. */
export interface ProposalView {
  /** The id of the proposal shown, or null. */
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
  /** Measures text. Without it, the tools lay out text without measuring it. */
  measureText?(deck: Deck, body: TextBody, width: number): TextExtent;
  /** Shows why accepting a proposal failed. */
  setStatus?(text: string, error?: boolean): void;
}

/**
 * How a view shows a proposal that arrives, so that a proposal from an agent does not interrupt the person:
 *
 * - "replace": it is the proposal that the view shows, on a newer version or revised. It takes the place of that one.
 * - "explicit": the person asked to see it. The view shows it unless it refuses an explicit request, as
 *   `SlideCanvas.canShowProposal({ trigger: "explicit" })` does during composition, a pointer operation or a modal dialog.
 * - "automatic": an agent made it on its own. The view shows it only while the person is idle, as
 *   `SlideCanvas.canShowProposal({ trigger: "automatic" })` tells.
 * - "wait": the view is accepting a proposal. Until the accept ends, only the proposal that it shows is updated.
 *
 * A proposal that the view does not show waits with the pending ones until the person opens it.
 */
export function proposalDisplay(arrival: {
  /** It is the proposal that the view shows, on a newer version; a revision that replaces that one; or another proposal. */
  relation?: "shown" | "revision" | "other";
  /**
   * The person asked to see it or the proposal that it revises: they chose it in a list, or the request that made it
   * came from the app and the focus stayed there.
   */
  asked?: boolean;
  /** The view is accepting a proposal. */
  accepting?: boolean;
}): "replace" | "explicit" | "automatic" | "wait" {
  const { relation = "other", asked = false, accepting = false } = arrival;
  if (relation === "shown") return "replace";
  if (accepting) return "wait";
  if (relation === "revision") return "replace";
  return asked ? "explicit" : "automatic";
}

/**
 * What an editor with a review screen does with a proposal that arrives, so that both reference apps follow one rule:
 *
 * - "swap": it is the proposal under review, on a newer version or revised. It takes that one's place, keeping the
 *   comment, the checks and the scroll position (R12).
 * - "open": its review opens at once. The person asked the agent for it, so it may interrupt editing (L9).
 * - "queue": it waits in the list. Another review is open, a decision is being applied, or the editor cannot take the
 *   view now. A review that is open says how many wait, and the next one opens when it ends with a decision (L10).
 */
export function proposalArrival(arrival: {
  /** The proposal under review, when a review is open. */
  reviewing?: string | undefined;
  /** Whether the proposal that arrived is the one under review or a revision of it. */
  revises?: boolean;
  /** A decision is being applied, so nothing may take the view until it ends. */
  accepting?: boolean;
  /** Whether the editor can take over the view now, as `SlideCanvas.canShowProposal` with an explicit trigger tells. */
  canShow?: boolean;
}): "swap" | "open" | "queue" {
  const { reviewing, revises = false, accepting = false, canShow = true } = arrival;
  if (reviewing !== undefined && revises) return "swap";
  if (accepting || reviewing !== undefined || !canShow) return "queue";
  return "open";
}

/** A proposal that arrived and whether the view showed it, or a proposal that left the pending ones and why. */
export type ProposalSessionEvent =
  | { kind: "proposal"; id: string; label: string; shown: boolean }
  | { kind: "closed"; id: string; status: ClosedProposalStatus };

export interface ProposalSession<D extends Deck = Deck> {
  /** The tools of the current Editor. A new Editor gets new tools, and the pending proposals are discarded. */
  readonly tools: DeckTools;
  /** Creates an Editor and connects the tools to it. Opening another document goes through it too. */
  readonly createEditor: (deck: D, options?: EditorOptions) => Editor;
  /**
   * Connects a view. A new proposal shows while the person is doing nothing else, and otherwise waits with the pending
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
  /** Accepts a proposal, or the variant and units the user chose. The view stays on the slide it shows. When accepting fails, the view tells why. */
  accept(id: string, selection?: AcceptSelection): ReturnType<DeckTools["accept"]>;
  reject(id: string, options?: { comment?: string }): void;
  /** Tells about proposals that arrive and leave, so that a list of them can follow, also when none is shown. */
  subscribe(listener: (event: ProposalSessionEvent) => void): () => void;
}

/** The options of the tools, except those the session sets. The session accepts proposals itself, so the host does not write them. */
export interface ProposalSessionOptions<D extends Deck = Deck>
  extends Omit<DeckToolsOptions, "measureText" | "onProposal" | "onProposalClosed"> {
  /** The host's Editor, if it uses its own. It receives the documents given to the session's createEditor. */
  createEditor?: (deck: D, options: EditorOptions) => Editor;
}

/**
 * With a view, create the Editor with `createDocumentEditor(deck, { document, createEditor: session.createEditor })` and
 * call `session.attach(canvas)` once the canvas exists. Without a view, `session.createEditor(deck)` is enough.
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
    if (!tools) throw new OperationError("not-ready", "Create the editor with createEditor.");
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
    if (report && status.status === "needs-rebuild")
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
        // Measure only once a view that can measure is attached. Without one, an automatic height is an error.
        get measureText() {
          return view?.measureText?.bind(view);
        },
        // The tools of an earlier editor may still report their proposals. They no longer belong to the view.
        onProposal: (pending) => {
          if (tools !== own) return;
          // The session cannot tell whether the person asked for the proposal. A host that can tell calls preview.
          const display = proposalDisplay({ relation: following === pending.id ? "revision" : "other" });
          following = undefined;
          let shown = false;
          if (view) {
            shown = view.showProposal(pending, display === "automatic" ? { whenIdle: true } : {}) !== false;
            if (display === "replace" && !shown) view.showProposal(null);
          }
          emit({ kind: "proposal", id: pending.id, label: pending.label, shown });
        },
        onProposalClosed: (id, status) => {
          if (tools !== own) return;
          if (view?.previewId === id) {
            if (status.status === "replaced") following = status.replacedBy;
            else view.showProposal(null, { stay: status.status === "accepted" || status.status === "partially-accepted" });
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
    accept(id, selection) {
      const own = requireTools();
      const result = own.accept(id, selection);
      if (!result.ok) {
        view?.setStatus?.(`Cannot apply the proposal: ${result.errors.map((e) => e.message).join(" / ")}`, true);
        // The proposal stays pending. Show it on the current version, or close it when it no longer applies.
        if (view?.previewId === id) refresh(own, false);
      }
      return result;
    },
    reject(id, options) {
      requireTools().reject(id, options);
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
  };
}

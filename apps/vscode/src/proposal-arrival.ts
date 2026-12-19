import { proposalDisplay } from "@ptica/llm-tools";

/** What the view knows when a proposal arrives from the extension. */
export interface Arrival {
  id: string;
  /** The proposal that this one revises. */
  revises: string | undefined;
  /** The person asked to see it or the proposal that it revises: they chose it in the list, or it is in review. */
  asked: boolean;
  /** The proposal in review, or the one that the view waits to show until its document catches up. */
  reviewing: string | undefined;
  /** Whether the review is open. A proposal can be in review while the view waits for its document, with no review open. */
  reviewOpen: boolean;
  /** Whether a proposal is being accepted. */
  accepting: boolean;
  /** Whether the canvas lets a proposal show now, as `SlideCanvas.canShowProposal` tells. */
  canShow(trigger: "explicit" | "automatic"): boolean;
}

/**
 * Whether the view shows a proposal that arrives, by the rule of `proposalDisplay` that the playground follows too. One
 * that it does not show waits in the list.
 */
export function showsArrival({ id, revises, asked, reviewing, reviewOpen, accepting, canShow }: Arrival): boolean {
  const shown = reviewOpen ? reviewing : undefined;
  const relation = shown === undefined ? "other" : shown === id ? "shown" : shown === revises ? "revision" : "other";
  const display = proposalDisplay({ relation, asked, accepting });
  if (display === "replace") return true;
  if (display === "wait") return false;
  // The review shows one proposal. An agent's proposal does not take its place, also while it waits for the document.
  if (display === "automatic" && reviewing !== undefined) return false;
  return canShow(display);
}

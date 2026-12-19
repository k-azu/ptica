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

/** Whether the view shows a proposal that arrives. One that it does not show waits in the list. */
export function showsArrival({ id, revises, asked, reviewing, reviewOpen, accepting, canShow }: Arrival): boolean {
  const followsReview = reviewing !== undefined && (reviewing === id || reviewing === revises);
  return !(
    (accepting && reviewing !== id) ||
    (!asked && reviewing !== undefined) ||
    (!(reviewOpen && followsReview) && !canShow(asked ? "explicit" : "automatic"))
  );
}

// The one-slide view of the review now belongs to the editor UI, which both hosts share. The webview still draws its
// own full-page review, so it keeps importing the view from here until it moves to the editor's review screen.
export {
  BEFORE_SIDE,
  CHANGED_CLASS,
  type Rect,
  ReviewFocus,
  type ReviewFocusOptions,
  type ReviewFocusSide,
  type ReviewFocusSlide,
  type ReviewFocusState,
  type ReviewFocusView,
  type Size,
  scaleSlide,
} from "@ptica/editor-ui";

/** The two versions of a slide that the full-page review of this app compares. */
export type ReviewSide = "before" | "after";

export const SIDE_LABELS: Readonly<Record<ReviewSide, string>> = { before: "変更前", after: "変更後" };

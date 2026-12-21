// The one-slide view of the review now belongs to the editor UI, which both hosts share. The webview still draws its
// own full-page review, so it keeps importing the view from here until it moves to the editor's review screen.
export {
  CHANGED_CLASS,
  type Rect,
  ReviewFocus,
  type ReviewFocusOptions,
  type ReviewFocusSlide,
  type ReviewFocusState,
  type ReviewFocusView,
  type ReviewSide,
  SIDE_LABELS,
  type Size,
  scaleSlide,
} from "@ptica/editor-ui";

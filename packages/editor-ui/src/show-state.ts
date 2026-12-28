// Where a presentation is. The audience's view and the presenter's draw this one state, so they cannot disagree.

export interface ShowState {
  /** The slide that shows. At the end, the last one that did. */
  readonly index: number;
  readonly ended: boolean;
  readonly black: boolean;
}

/** To a slide by its place in the document, along the slides that a presentation does not skip, or to the hidden one that comes next. */
export type ShowMove = "next" | "hidden" | "previous" | "first" | "last" | number;

type ShowSlides = readonly { readonly hidden?: boolean }[];

const shownBeside = (slides: ShowSlides, from: number, step: 1 | -1): number | undefined => {
  let index = from + step;
  while (slides[index]?.hidden) index += step;
  return slides[index] && index;
};

/** The slide after this one, or undefined when the end comes next. */
export const nextShown = (slides: ShowSlides, { index, ended }: ShowState): number | undefined =>
  ended ? undefined : shownBeside(slides, index, 1);

/** The hidden slides between this one and the next that shows, or the end. */
export function hiddenAhead(slides: ShowSlides, { index }: ShowState): { first: number; last: number } | undefined {
  let last = index;
  while (slides[last + 1]?.hidden) last++;
  return last > index ? { first: index + 1, last } : undefined;
}

/** The state after a move, or undefined when it leaves the presentation: the end comes after the last slide, and one more move leaves it. */
export function moveShow(slides: ShowSlides, state: ShowState, move: ShowMove): ShowState | undefined {
  const at = (index: number | undefined): ShowState => ({ ...state, index: index ?? state.index, ended: false });
  if (typeof move === "number") return slides[move] ? at(move) : state;
  if (move === "hidden") {
    const ahead = hiddenAhead(slides, state);
    return ahead ? at(ahead.first) : state;
  }
  if (move === "first") return at(shownBeside(slides, -1, 1));
  if (move === "last") return at(shownBeside(slides, slides.length, -1));
  if (move === "previous") return at(state.ended ? state.index : shownBeside(slides, state.index, -1));
  if (state.ended) return undefined;
  const next = nextShown(slides, state);
  return next === undefined ? { ...state, ended: true } : at(next);
}

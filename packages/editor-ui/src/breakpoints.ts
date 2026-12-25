// The widths of the editor, in CSS px, at which its layout changes. They stand only here: EditorShell marks the editor
// with data-narrow and data-small and the canvas with data-tight, and the style sheet reads the marks instead of asking for
// the width of the window.
// Only the frame, which shows before a script runs, asks for the width in styles of its own.

const NARROW = 900;
const SMALL = 640;
const TIGHT = 480;

/** The slide list does not fit beside the slide, so it closes, and it opens over the slide. */
export const isNarrow = (width: number): boolean => width <= NARROW;

/** The right panel does not fit beside the slide either, and the header has no words. */
export const isSmall = (width: number): boolean => width < SMALL;

/** The canvas, of which the panels take their part, has no room for the names of the insert tools. */
export const isTight = (width: number): boolean => width < TIGHT;

/** The media queries that hold at the same widths as isNarrow and isSmall. */
export const MEDIA = { narrow: `(width <= ${NARROW}px)`, small: `(width < ${SMALL}px)` };

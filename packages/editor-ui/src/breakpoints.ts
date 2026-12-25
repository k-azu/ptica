// The widths of the editor, in CSS px, at which its layout changes. They stand only here: EditorShell marks the editor
// with data-narrow and data-small, and the style sheet reads the marks instead of asking for the width of the window.

const NARROW = 900;
const SMALL = 640;

/** The slide list does not fit beside the slide, so it closes, and it opens over the slide. */
export const isNarrow = (width: number): boolean => width <= NARROW;

/** The right panel does not fit beside the slide either, and the header has no words. */
export const isSmall = (width: number): boolean => width < SMALL;

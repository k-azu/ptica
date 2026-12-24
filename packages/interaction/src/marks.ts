/**
 * The colors of the marks that the editor draws on a slide: frames, handles, guides and connection points. They are the
 * same in every theme, since the ground is the slide. Each mark has a halo, which shows it on a shape of any color.
 */
export const MARKS = {
  /** What is selected, and what a drag holds. */
  accent: "#7861e9",
  halo: "#ffffff",
  /** What a drag snaps to: the lines of an alignment and the points that a connector ends at. */
  guide: "#e43b79",
  /** The handles that change a geometry instead of a size. */
  adjust: "#ffd43b",
  adjustEdge: "#8f6b00",
  /** The numbers between two guides, on the halo. */
  ink: "#202020",
} as const;

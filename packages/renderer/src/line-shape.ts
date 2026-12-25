// How dashes and the ends of lines look, for the slide and for the pictures of a control that offers them.
import type { Line } from "@ptica/core/app-api";

type SolidLine = Extract<Line, { kind: "solid" }>;

const DASH: Record<SolidLine["dash"], readonly number[]> = {
  solid: [],
  sysDot: [1, 1],
  sysDash: [3, 1],
  dash: [4, 3],
  dashDot: [4, 3, 1, 3],
  lgDash: [8, 3],
};
/** The lengths of the dashes and the gaps of a line. */
export const dashLengths = (dash: SolidLine["dash"], width: number): number[] => DASH[dash].map((part) => part * width);

const END_SIZE = { sm: 2, med: 3, lg: 5 } as const;

interface LineEndShape {
  /** The path in a box of 10 by 10, whose tip is at the middle of the right side. */
  readonly d: string;
  /** The length of the box along the line, and its height across the line. */
  readonly length: number;
  readonly height: number;
  /** Where the end of the line is in the box. */
  readonly tip: number;
  /** How far the line stops before its end, so that its flat end does not stand out beside the tip. */
  readonly cut: number;
}
/** What is drawn at an end of a line. The size counts from base, which has a minimum for thin lines. */
export function lineEndShape({ type, ...size }: SolidLine["headEnd"], width: number, base: number): LineEndShape | undefined {
  if (type === "none") return undefined;
  const open = type === "arrow";
  const length = base * END_SIZE[size.length] + (open ? width : 0);
  const height = base * END_SIZE[size.width] + (open ? width : 0);
  const centered = type === "diamond" || type === "oval";
  // An open arrow has its outer tip at the end too. A stroked polyline would lose its tip at the box of the marker.
  const inner = Math.min(5, 10 * width * Math.hypot(1 / length, 2 / height));
  const paths = {
    triangle: "M0,0 L10,5 L0,10 Z",
    stealth: "M0,0 L10,5 L0,10 L3,5 Z",
    diamond: "M0,5 L5,0 L10,5 L5,10 Z",
    oval: "M0,5 A5,5 0 1,0 10,5 A5,5 0 1,0 0,5",
    arrow: `M0,0 L10,5 L0,10 L0,${10 - inner / 2} L${10 - inner},5 L0,${inner / 2} Z`,
  };
  return { d: paths[type], length, height, tip: centered ? 5 : 10, cut: centered ? 0 : (width * length) / height };
}

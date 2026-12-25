// What a tool puts on the slide: a thing with a frame, or a line between two ends.
import {
  addSlide,
  applyOperation,
  type Connection,
  createLine,
  type Deck,
  type Frame,
  findSurface,
  type ImageAsset,
  type Operation,
  type ShapeElement,
  type SlideElement,
} from "@ptica/core/app-api";
import type { CONNECTOR_NAMES } from "./command-names.ts";

export interface Point {
  readonly x: number;
  readonly y: number;
}
export interface Size {
  readonly cx: number;
  readonly cy: number;
}

interface NewBase {
  /** What the state of the canvas tells of the tool. */
  readonly tool: string;
  /** What the person calls it, for the status line and the history. */
  readonly name: string;
  /** The images that go into the document with it. */
  readonly images?: readonly { readonly asset: ImageAsset; readonly bytes: Uint8Array }[];
  /** What the person goes on with once it is on the slide. */
  readonly after?: ((id: string) => void) | undefined;
}
export interface NewBox extends NewBase {
  /** The size that a press gives. `room` is what the slide has to the right of the place and below it. */
  readonly size: (room: Size) => Size;
  /** Width by height, which a drag keeps. */
  readonly ratio?: number | undefined;
  /** It may get smaller to find a free place. */
  readonly shrinks: boolean;
  /** `drawn` says that a drag gave the frame. */
  readonly build: (id: string, frame: Frame, drawn: boolean) => SlideElement;
}
export interface NewLine extends NewBase {
  readonly connector: keyof typeof CONNECTOR_NAMES;
  readonly arrow: boolean;
}
export type NewThing = NewBox | NewLine;

/** An end of a new line, with what it connects to. */
export interface LineEnd extends Point {
  readonly connection?: Connection | undefined;
}

/** The thin black line around a new shape, and of a new line. */
export const PEN = {
  kind: "solid",
  color: { kind: "theme", value: "dk1" },
  width: 12700,
  dash: "solid",
  headEnd: { type: "none", width: "med", length: "med" },
  tailEnd: { type: "none", width: "med", length: "med" },
} as const satisfies ShapeElement["line"];

/** A line of a kind between two ends. The editor finds the way of an elbow and of a curve when it applies the change. */
export function buildLine(id: string, { connector, arrow }: NewLine, start: LineEnd, end: LineEnd): ShapeElement {
  const round = ({ x, y }: Point) => ({ x: Math.round(x), y: Math.round(y) });
  const connections = {
    ...(start.connection && { start: start.connection }),
    ...(end.connection && { end: end.connection }),
  };
  return createLine(id, round(start), round(end), {
    line: arrow ? { ...PEN, tailEnd: { ...PEN.tailEnd, type: "triangle" } } : PEN,
    ...(connector !== "straight" && { routing: "auto" }),
    ...(connector === "curved" && { geometry: "curvedConnector3" }),
    ...((start.connection || end.connection) && { connections }),
  });
}

/** How far a line goes that is placed with a press: an elbow and a curve show their form only between two heights. */
export const lineSize = ({ connector }: NewLine, slide: Size): Size => ({
  cx: Math.round(slide.cx * 0.2),
  cy: connector === "straight" ? 0 : Math.round(slide.cy * 0.2),
});

/** Puts an element in front of the others on a slide, a layout or a master, or on the first slide of a document without one. */
export function insertOperations(deck: Deck, slideId: string | null, element: SlideElement): Operation[] {
  const shown = slideId === null ? undefined : findSurface(deck, slideId);
  const added = shown || deck.slides.length ? [] : addSlide(deck, `slide-${crypto.randomUUID()}`);
  const surface = shown ?? added.reduce((next, operation) => applyOperation(next, operation).deck, deck).slides[0]!;
  return [...added, { type: "insertElement", slideId: surface.id, parentId: null, index: surface.elements.length, element }];
}

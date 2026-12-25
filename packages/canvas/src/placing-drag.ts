// A drag that gives a new thing its place and its size, or a new line its ends. It leaves the document as it is until it
// ends.
import {
  type Connection,
  createFrame,
  type Deck,
  type Frame,
  OperationError,
  type Rect,
  type SlideElement,
  type SnapGuide,
} from "@ptica/core/app-api";
import { connectionSites, isElementVisible, snapPoint, snapToGrid, visualBounds } from "@ptica/core/engine";
import type { CanvasHost } from "./canvas-host.ts";
import type { ConnectionSiteMark } from "./canvas-preview.ts";
import { buildLine, type LineEnd, type NewThing, type Point, type Size } from "./new-thing.ts";

/** How near an edge or the grid holds a corner, and a connection site the end of a line, in CSS px. */
const SNAP_DISTANCE = 6;
const SITE_DISTANCE = 8;
/** How near an element shows its connection sites. */
const SITES_SHOWN = 16;
/** Shift holds a line to steps of 45 degrees. */
const TURN_STEP = Math.PI / 4;

export type ConnectionSite = Connection & Point;
type DragHost = Pick<CanvasHost, "editor" | "model" | "zoom" | "guides" | "emuPerPx">;

export interface PlacingKeys {
  /** false places it freely, as with Alt. */
  readonly snap?: boolean;
  /** Shift: a box gets even sides, and a line turns in steps. */
  readonly constrain?: boolean;
}
interface PlacingPreview {
  readonly size: { readonly kind: "size" } & Size;
  readonly guides: readonly SnapGuide[];
  /** The frame of a thing so far. */
  readonly box?: Frame;
  /** The document with a line so far, and where the line can connect. */
  readonly deck?: Deck;
  readonly sites?: readonly ConnectionSiteMark[];
}

export class PlacingDrag {
  readonly thing: NewThing;
  /** The connection site that a line begins at, whatever is near it. */
  readonly from: ConnectionSite | undefined;
  readonly #h: DragHost;
  readonly #start: Point;
  readonly #id = `element-${crypto.randomUUID()}`;
  readonly #deck: Deck;
  readonly #slideIndex: number;
  readonly #sites: readonly ConnectionSite[];

  /** `start` is in EMU on the slide. */
  constructor(host: DragHost, thing: NewThing, start: Point, from?: ConnectionSite) {
    this.#h = host;
    this.thing = thing;
    this.#start = start;
    this.from = from;
    this.#deck = host.editor.drawingDeck();
    this.#slideIndex = host.model.slideIndex;
    this.#sites = "connector" in thing ? this.#elements().flatMap(connectionSites) : [];
  }

  preview(end: Point, keys: PlacingKeys): PlacingPreview {
    const thing = this.thing;
    if (!("connector" in thing)) {
      const { box, guides } = this.#frame(end, keys);
      return { box, guides, size: { kind: "size", cx: box.cx, cy: box.cy } };
    }
    const ends = this.#ends(end, keys);
    const size = { kind: "size", cx: Math.abs(ends[1].x - ends[0].x), cy: Math.abs(ends[1].y - ends[0].y) } as const;
    const { editor } = this.#h;
    const { preview, errors } = editor.propose({
      baseVersion: editor.version,
      operations: editor.storeDrawingOperations([
        {
          type: "insertElement",
          slideId: this.#deck.slides[this.#slideIndex]!.id,
          parentId: null,
          index: Number.MAX_SAFE_INTEGER,
          element: buildLine(this.#id, thing, ...ends),
        },
      ]),
      origin: "user",
      label: thing.name,
    });
    if (!preview) throw new OperationError("invalid-drag", errors.map((error) => error.message).join(" / "));
    return { size, guides: [], deck: preview, sites: this.#shownSites(end, ends) };
  }

  /** The thing where the drag ends. */
  build(id: string, end: Point, keys: PlacingKeys): SlideElement {
    const thing = this.thing;
    return "connector" in thing ? buildLine(id, thing, ...this.#ends(end, keys)) : thing.build(id, this.#frame(end, keys).box, true);
  }

  #elements(): SlideElement[] {
    return this.#deck.slides[this.#slideIndex]!.elements.filter((element) => isElementVisible(this.#deck, element));
  }

  /** The frame between two corners, which meet the edges of other elements and the grid as in any other drag. */
  #frame(point: Point, keys: PlacingKeys): { box: Frame; guides: SnapGuide[] } {
    const { zoom, guides: view, emuPerPx } = this.#h;
    const { slideSize } = this.#deck;
    const snaps = keys.snap !== false;
    const corner = (at: Point) => {
      if (!snaps) return { ...at, guides: [] };
      const snapped = snapPoint(this.#deck, this.#slideIndex, at, (SNAP_DISTANCE * emuPerPx()) / zoom);
      const held = (axis: "x" | "y") => snapped.guides.some((guide) => guide.axis === axis);
      const { snapToGrid: grid, gridSpacing } = view;
      return {
        x: grid && !held("x") ? snapToGrid(at.x, slideSize.cx / 2, gridSpacing) : snapped.x,
        y: grid && !held("y") ? snapToGrid(at.y, slideSize.cy / 2, gridSpacing) : snapped.y,
        guides: snapped.guides,
      };
    };
    const start = corner(this.#start),
      end = corner(point);
    const ratio = ("ratio" in this.thing && this.thing.ratio) || (keys.constrain ? 1 : undefined);
    let cx = Math.abs(end.x - start.x),
      cy = Math.abs(end.y - start.y);
    if (ratio) {
      cx = Math.max(cx, cy * ratio);
      cy = cx / ratio;
    }
    cx = Math.max(1, Math.round(cx));
    cy = Math.max(1, Math.round(cy));
    const box = createFrame(
      Math.round(end.x < start.x ? start.x - cx : start.x),
      Math.round(end.y < start.y ? start.y - cy : start.y),
      cx,
      cy,
    );
    // The ratio may take the corner away from the line that it met.
    const reached = { x: end.x < start.x ? box.x : box.x + cx, y: end.y < start.y ? box.y : box.y + cy };
    return { box, guides: end.guides.filter(({ axis, position }) => Math.abs(reached[axis] - position) <= 1) };
  }

  #ends(point: Point, keys: PlacingKeys): [LineEnd, LineEnd] {
    const start = this.from ? atSite(this.from) : this.#lineEnd(this.#start, keys);
    if (keys.constrain) {
      const x = point.x - start.x,
        y = point.y - start.y,
        angle = Math.round(Math.atan2(y, x) / TURN_STEP) * TURN_STEP,
        length = x * Math.cos(angle) + y * Math.sin(angle);
      return [start, { x: start.x + length * Math.cos(angle), y: start.y + length * Math.sin(angle) }];
    }
    const under = this.from && keys.snap !== false ? this.#siteUnder(point, this.from.elementId) : undefined;
    return [start, under ? atSite(under) : this.#lineEnd(point, keys, start.connection?.elementId)];
  }

  /** An end of the line: on the nearest connection site that is near enough, but not one of `except`. */
  #lineEnd(point: Point, keys: PlacingKeys, except?: string): LineEnd {
    if (keys.snap === false) return point;
    const site = nearest(
      this.#sites.filter(({ elementId }) => elementId !== except),
      point,
    );
    return site && distance(site, point) <= (SITE_DISTANCE * this.#h.emuPerPx()) / this.#h.zoom ? atSite(site) : point;
  }

  /**
   * The nearest site of the element under a point, so that a connector drawn from an element ends at one when it is dropped
   * anywhere on it. What holds the element that it comes from, such as a card behind it, is not meant.
   */
  #siteUnder(point: Point, from: string): ConnectionSite | undefined {
    const elements = this.#elements();
    const source = visualBounds(elements.find(({ id }) => id === from)!);
    const target = elements.findLast((element) => element.id !== from && inside(point, visualBounds(element)));
    if (!target || holds(visualBounds(target), source)) return undefined;
    return nearest(connectionSites(target), point);
  }

  #shownSites(point: Point, ends: readonly LineEnd[]): ConnectionSiteMark[] {
    const scale = this.#h.emuPerPx();
    const margin = (SITES_SHOWN * scale) / this.#h.zoom;
    const near = new Set(this.#elements().flatMap((element) => (inside(point, visualBounds(element), margin) ? [element.id] : [])));
    return this.#sites
      .map((site) => ({
        ...site,
        active: ends.some(({ connection }) => connection?.elementId === site.elementId && connection.side === site.side),
      }))
      .filter(({ active, elementId }) => active || near.has(elementId));
  }
}

const atSite = ({ elementId, side, x, y }: ConnectionSite): LineEnd => ({ x, y, connection: { elementId, side } });
const distance = (a: Point, b: Point) => Math.hypot(a.x - b.x, a.y - b.y);
/** Of two that are as near, the one in front. */
const nearest = (sites: readonly ConnectionSite[], point: Point): ConnectionSite | undefined =>
  sites.reduce<ConnectionSite | undefined>(
    (best, site) => (best && distance(best, point) < distance(site, point) ? best : site),
    undefined,
  );
const inside = ({ x, y }: Point, box: Rect, margin = 0) =>
  x >= box.x - margin && x <= box.x + box.cx + margin && y >= box.y - margin && y <= box.y + box.cy + margin;
const holds = (outer: Rect, inner: Rect) => inside(inner, outer) && inside({ x: inner.x + inner.cx, y: inner.y + inner.cy }, outer);

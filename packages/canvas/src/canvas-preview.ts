// What a pointer gesture shows while it lasts, outside the state: slide elements moved by translate only, the slide
// drawn from a preview document, the frames and handles of what is being changed, snap guides, connection sites, the number near
// the pointer and the marquee. Clearing it removes all of that, so a cancelled or failed gesture leaves nothing behind.
import type { Deck, Rect, Surface } from "@ptica/core/app-api";
import { HANDLE_UNIT, MARKS } from "@ptica/interaction";
import type { SlideView } from "@ptica/renderer/adapter";
import { centimeters } from "./drag-value.ts";

interface SnapGuide {
  axis: "x" | "y";
  /** EMU from the slide edge. */
  position: number;
  /** The center line of a move held to one direction with Shift, drawn dashed. */
  track?: boolean;
}

/** One of the equal distances between elements along an axis, in EMU. `at` is where it is drawn on the other axis. */
interface GapMark {
  axis: "x" | "y";
  from: number;
  to: number;
  at: number;
}

export interface ConnectionSiteMark {
  elementId: string;
  side: string;
  /** EMU on the slide. */
  x: number;
  y: number;
  /** The site that the line end connects to now. */
  active: boolean;
}

/** A length on the screen, whatever the zoom. */
const units = (n: number) => `calc(${n} * var(${HANDLE_UNIT}))`;
/** How far the number of a drag stays from the pointer, in CSS px. */
const VALUE_DISTANCE = 16;

export class CanvasPreview {
  readonly #doc: Document;
  readonly #stage: SlideView;
  readonly #overlay: HTMLElement;
  readonly #marqueeLayer: HTMLElement;
  /** Nodes moved by translate only, on the slide and in the overlay. */
  readonly #translated = new Set<HTMLElement>();
  /** Whether the slide or the overlay show preview content that only drawing the state again removes. */
  #drawn = false;
  #marquee: HTMLElement | undefined;
  #value: HTMLElement | undefined;

  constructor(doc: Document, stage: SlideView, overlay: HTMLElement, marqueeLayer: HTMLElement) {
    this.#doc = doc;
    this.#stage = stage;
    this.#overlay = overlay;
    this.#marqueeLayer = marqueeLayer;
  }

  /**
   * Moves drawn nodes by an offset without laying out the slide again: only compositing changes. The frames of what is
   * selected move with them. Both offsets are values of the CSS property translate.
   */
  translate(nodes: Iterable<HTMLElement>, offset: string, selection = offset): void {
    const move = (node: HTMLElement, by: string) => {
      node.style.willChange = "translate";
      node.style.translate = by;
      this.#translated.add(node);
    };
    for (const node of nodes) move(node, offset);
    const marks = this.#overlay.querySelector<HTMLElement>(".pg-marks");
    if (marks) move(marks, selection);
  }

  /** Draws the slide from a preview document, as when a move also changes connected lines. */
  draw(deck: Deck, slide: Surface): void {
    this.#restore();
    this.#stage.update(deck, slide);
    this.#drawn = true;
  }

  /** Shows the frames and handles for what a handle changes in place of those of the state. */
  overlay(nodes: readonly HTMLElement[]): void {
    this.#overlay.replaceChildren(...nodes);
    this.#drawn = true;
  }

  /** Shows where a new thing goes in place of the frames of the state. scale is EMU per CSS px. */
  newBox(box: Rect | undefined, scale: number): void {
    if (!box) {
      this.overlay([]);
      return;
    }
    const node = this.#el("pg-new-box");
    Object.assign(node.style, {
      position: "absolute",
      pointerEvents: "none",
      boxSizing: "border-box",
      left: `${box.x / scale}px`,
      top: `${box.y / scale}px`,
      width: `${box.cx / scale}px`,
      height: `${box.cy / scale}px`,
      border: `${units(1.5)} dashed ${MARKS.accent}`,
      boxShadow: `0 0 0 ${units(1)} ${MARKS.halo}`,
      background: `${MARKS.accent}1f`,
    });
    this.overlay([node]);
  }

  /** Shows the frames of the open groups, which follow the children that a gesture moves. */
  openGroups(nodes: readonly HTMLElement[]): void {
    for (const node of this.#overlay.querySelectorAll("[data-open-group]")) node.remove();
    this.#overlay.prepend(...nodes);
    this.#drawn = true;
  }

  /**
   * Shows snap guides and the equal distances between elements in place of the ones shown before. scale is EMU per CSS
   * px.
   */
  guides(guides: readonly SnapGuide[], gaps: readonly GapMark[], scale: number): void {
    for (const node of this.#overlay.querySelectorAll(".pg-guide")) node.remove();
    const halo = `0 0 0 ${units(1)} ${MARKS.halo}`;
    for (const guide of guides) {
      const node = this.#el("pg-guide");
      if (guide.track) node.dataset.track = "true";
      const line = `${units(1)} ${guide.track ? "dashed" : "solid"} ${MARKS.guide}`;
      Object.assign(node.style, {
        position: "absolute",
        pointerEvents: "none",
        boxShadow: halo,
        ...(guide.axis === "x"
          ? { left: `${guide.position / scale}px`, top: "0", width: "0", height: "100%", borderLeft: line }
          : { top: `${guide.position / scale}px`, left: "0", height: "0", width: "100%", borderTop: line }),
      });
      this.#overlay.append(node);
    }
    for (const { axis, from, to, at } of gaps) {
      const along = axis === "x" ? (["left", "width"] as const) : (["top", "height"] as const),
        across = axis === "x" ? (["top", "height"] as const) : (["left", "width"] as const);
      const node = this.#el("pg-guide");
      node.dataset.gap = axis;
      const end = `${units(1)} solid ${MARKS.guide}`;
      Object.assign(node.style, {
        position: "absolute",
        pointerEvents: "none",
        display: "grid",
        placeItems: "center",
        boxSizing: "border-box",
        [along[0]]: `${from / scale}px`,
        [along[1]]: `${(to - from) / scale}px`,
        [across[0]]: `calc(${at / scale}px - ${units(4)})`,
        [across[1]]: units(8),
        ...(axis === "x" ? { borderLeft: end, borderRight: end } : { borderTop: end, borderBottom: end }),
      });
      const line = this.#el("pg-gap-line");
      Object.assign(line.style, {
        gridArea: "1 / 1",
        [along[1]]: "100%",
        [across[1]]: units(1),
        background: MARKS.guide,
        boxShadow: halo,
      });
      const number = this.#el("pg-gap-size");
      number.textContent = centimeters(to - from);
      Object.assign(number.style, {
        gridArea: "1 / 1",
        zIndex: "1",
        padding: `0 ${units(4)}`,
        borderRadius: units(4),
        background: MARKS.halo,
        color: MARKS.ink,
        font: `600 ${units(11)} / ${units(16)} var(--pg-font-ui)`,
        whiteSpace: "nowrap",
      });
      node.append(line, number);
      this.#overlay.append(node);
    }
  }

  /**
   * Shows what a drag changes near the pointer, at a point in CSS px of the marquee layer: to the right, or as far to
   * the right as a layer of this size has room, and below, or above at the bottom of the layer.
   */
  value(text: string | undefined, at: { x: number; y: number }, room: { width: number; height: number }): void {
    if (!text) {
      this.#removeValue();
      return;
    }
    if (!this.#value) {
      this.#value = this.#el("pg-drag-value");
      this.#marqueeLayer.append(this.#value);
    }
    if (this.#value.textContent !== text) this.#value.textContent = text;
    const x = `min(${at.x + VALUE_DISTANCE}px, ${room.width}px - 100%)`;
    const y = at.y + 60 > room.height ? `${at.y - VALUE_DISTANCE}px - 100%` : `${at.y + VALUE_DISTANCE}px`;
    this.#value.style.transform = `translate(${x}, calc(${y}))`;
  }

  #removeValue(): void {
    this.#value?.remove();
    this.#value = undefined;
  }

  /** Shows the connection sites that a line end can snap to. scale is EMU per CSS px. */
  sites(sites: readonly ConnectionSiteMark[], scale: number): void {
    for (const site of sites) {
      const dot = this.#el("pg-connection-site");
      dot.dataset.connectionSite = site.elementId;
      dot.dataset.connectionSide = site.side;
      if (site.active) dot.dataset.active = "true";
      Object.assign(dot.style, {
        position: "absolute",
        pointerEvents: "none",
        left: `calc(${site.x / scale}px - ${units(4)})`,
        top: `calc(${site.y / scale}px - ${units(4)})`,
        width: units(8),
        height: units(8),
        borderRadius: "50%",
        boxSizing: "border-box",
        border: `${units(1)} solid ${MARKS.guide}`,
        background: site.active ? MARKS.guide : MARKS.halo,
        boxShadow: `0 0 0 ${units(1)} ${MARKS.halo}`,
      });
      this.#overlay.append(dot);
    }
  }

  /** Shows the marquee at this position in the marquee layer, in CSS px. */
  marquee(box: { left: number; top: number; width: number; height: number }): void {
    const node = this.#el("pg-selection");
    node.dataset.marquee = "true";
    Object.assign(node.style, {
      left: `${box.left}px`,
      top: `${box.top}px`,
      width: `${box.width}px`,
      height: `${box.height}px`,
      background: `${MARKS.accent}18`,
    });
    // This layer also holds the rulers and the find box, so only the marquee is replaced.
    this.#marquee?.remove();
    this.#marquee = node;
    this.#marqueeLayer.append(node);
  }

  removeMarquee(): void {
    this.#marquee?.remove();
    this.#marquee = undefined;
  }

  /**
   * Ends the preview of a gesture: puts moved nodes back and removes guides, sites and the marquee. Returns true when
   * the slide or the overlay still show a preview, which only drawing the state again removes.
   */
  clear(): boolean {
    this.#restore();
    for (const node of this.#overlay.querySelectorAll(".pg-guide, .pg-connection-site")) node.remove();
    this.removeMarquee();
    this.#removeValue();
    const drawn = this.#drawn;
    this.#drawn = false;
    return drawn;
  }

  /** Called when the canvas draws the state, which replaces what the overlay and the slide show of a preview. */
  reset(): void {
    this.#restore();
    this.#removeValue();
    this.#drawn = false;
  }

  #restore(): void {
    for (const node of this.#translated) {
      node.style.translate = "";
      node.style.willChange = "";
    }
    this.#translated.clear();
  }

  #el(className: string): HTMLElement {
    const node = this.#doc.createElement("div");
    node.className = className;
    return node;
  }
}

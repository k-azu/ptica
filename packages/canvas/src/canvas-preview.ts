// What a pointer gesture shows while it lasts, outside the state: slide elements moved by translate only, the slide
// drawn from a preview document, the handles of the element being changed, snap guides, connection sites and the
// marquee. Clearing it removes all of that, so a cancelled or failed gesture leaves nothing behind.
import type { Deck, Slide } from "@ptica/core/app-api";
import { HANDLE_UNIT, MARKS } from "@ptica/interaction";
import type { SlideView } from "@ptica/renderer/adapter";

export interface SnapGuide {
  axis: "x" | "y";
  /** EMU from the slide edge. */
  position: number;
  /** The center line of a move held to one direction with Shift, drawn dashed. */
  track?: boolean;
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

  constructor(doc: Document, stage: SlideView, overlay: HTMLElement, marqueeLayer: HTMLElement) {
    this.#doc = doc;
    this.#stage = stage;
    this.#overlay = overlay;
    this.#marqueeLayer = marqueeLayer;
  }

  /**
   * Moves the drawn nodes of the elements with ids by an offset without laying out the slide again: only compositing
   * changes. Overlay nodes of the same elements move with them.
   */
  translate(nodes: Iterable<HTMLElement>, ids: readonly string[], offset: string): void {
    const move = (node: HTMLElement) => {
      node.style.willChange = "translate";
      node.style.translate = offset;
      this.#translated.add(node);
    };
    for (const node of nodes) move(node);
    for (const node of this.#overlay.children as unknown as HTMLElement[]) if (ids.includes(node.dataset.elementId ?? "")) move(node);
  }

  /** Draws the slide from a preview document, as when a move also changes connected lines. */
  draw(deck: Deck, slide: Slide): void {
    this.#restore();
    this.#stage.update(deck, slide);
    this.#drawn = true;
  }

  /** Shows only these handles in the overlay, for the element that a handle changes. */
  handles(node: HTMLElement): void {
    this.#overlay.replaceChildren(node);
    this.#drawn = true;
  }

  /** Shows snap guides in place of the ones shown before. scale is EMU per CSS px. */
  guides(guides: readonly SnapGuide[], scale: number): void {
    for (const node of this.#overlay.querySelectorAll(".pg-guide")) node.remove();
    for (const guide of guides) {
      const node = this.#el("pg-guide");
      if (guide.track) node.dataset.track = "true";
      const line = `${units(1)} ${guide.track ? "dashed" : "solid"} ${MARKS.guide}`;
      Object.assign(node.style, {
        position: "absolute",
        pointerEvents: "none",
        boxShadow: `0 0 0 ${units(1)} ${MARKS.halo}`,
        ...(guide.axis === "x"
          ? { left: `${guide.position / scale}px`, top: "0", width: "0", height: "100%", borderLeft: line }
          : { top: `${guide.position / scale}px`, left: "0", height: "0", width: "100%", borderTop: line }),
      });
      this.#overlay.append(node);
    }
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
    const drawn = this.#drawn;
    this.#drawn = false;
    return drawn;
  }

  /** Called when the canvas draws the state, which replaces any preview: only moved nodes need to be put back. */
  reset(): void {
    this.#restore();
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

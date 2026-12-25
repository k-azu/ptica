// The part of an element that the person chose with one more press on it, such as a series of a chart, and its outline over
// the slide. A renderer marks what belongs to a part with data-part.
import type { SlideCanvas } from "@ptica/canvas";
import { drawnElement } from "@ptica/renderer/engine";

/** A press that moves further than this is a drag, in CSS px. A finger slips more. */
const DRAG_THRESHOLD = { mouse: 3, touch: 8 };
/** How far beside a thin line a press still counts for it, in CSS px. */
const REACH = 4;
const SVG = "http://www.w3.org/2000/svg";

const drawn = ({ view }: SlideCanvas, id: string) => drawnElement(view.layout.surface, id);

const isShape = (node: Element): node is SVGGeometryElement => "isPointInFill" in node;

/** The part that is drawn at a point of the screen, the topmost one. What is not interactive gets no events, so the shapes tell. */
function partAt(root: Element, x: number, y: number): string | undefined {
  const marks = [...root.querySelectorAll<SVGGraphicsElement>("[data-part]")].reverse();
  const hits = (reach: number) =>
    marks.find((mark) => {
      const box = mark.getBoundingClientRect();
      if (x < box.left - reach || x > box.right + reach || y < box.top - reach || y > box.bottom + reach) return false;
      const matrix = isShape(mark) ? mark.getScreenCTM()?.inverse() : undefined;
      if (!isShape(mark) || !matrix) return true;
      const filled = mark.getAttribute("fill") !== "none";
      const around = reach ? [0, 1, 2, 3, 4, 5, 6, 7].map((turn) => (turn * Math.PI) / 4) : [0];
      return around.some((angle) => {
        const point = new DOMPoint(x + reach * Math.cos(angle), y + reach * Math.sin(angle)).matrixTransform(matrix);
        return (filled && mark.isPointInFill(point)) || mark.isPointInStroke(point);
      });
    });
  return (hits(0) ?? hits(REACH / 2) ?? hits(REACH))?.getAttribute("data-part") ?? undefined;
}

export class PartSelection {
  readonly #canvas: SlideCanvas;
  readonly #layer: HTMLElement;
  readonly #changed: () => void;
  readonly #listening = new AbortController();
  #chosen: { readonly id: string; readonly part: string } | undefined;
  #press: { readonly id: string; readonly pointerId: number; readonly x: number; readonly y: number } | undefined;

  constructor(canvas: SlideCanvas, layer: HTMLElement, changed: () => void) {
    this.#canvas = canvas;
    this.#layer = layer;
    this.#changed = changed;
    const { surface } = canvas.view.layout;
    const options = { capture: true, signal: this.#listening.signal };
    surface.addEventListener("pointerdown", this.#down, options);
    surface.ownerDocument.defaultView!.addEventListener("pointerup", this.#up, options);
    surface.ownerDocument.defaultView!.addEventListener("pointercancel", this.#cancel, options);
  }
  dispose(): void {
    this.#listening.abort();
  }

  of(id: string): string | undefined {
    return this.#chosen?.id === id ? this.#chosen.part : undefined;
  }

  /** Goes back to the whole element. Returns whether a part was chosen. */
  clear(): boolean {
    this.#press = undefined;
    if (!this.#chosen) return false;
    this.#choose(undefined);
    return true;
  }

  #choose(chosen: { id: string; part: string } | undefined): void {
    if (chosen?.id === this.#chosen?.id && chosen?.part === this.#chosen?.part) return;
    this.#chosen = chosen;
    this.#outline();
    this.#changed();
  }

  /** The canvas drew the slide, or its zoom changed. */
  update(): void {
    if (!this.#chosen) return;
    const { selection } = this.#canvas.state;
    const { id, part } = this.#chosen;
    const gone = selection.length !== 1 || selection[0] !== id || !this.#marks(id, part).length;
    // The bubble and the panel draw after this, so they need no word of it.
    if (gone) this.#chosen = undefined;
    this.#outline();
  }

  /** The shapes of a part. Its texts have no outline of their own. */
  #marks(id: string, part: string): SVGGraphicsElement[] {
    return [...(drawn(this.#canvas, id)?.querySelectorAll<SVGGraphicsElement>(`[data-part="${part}"]`) ?? [])].filter(
      (mark) => mark.localName !== "text",
    );
  }

  /** Draws the shapes of the part again over the slide, each with an accent line and a halo that shows on any color. */
  #outline(): void {
    const layer = this.#layer;
    if (!this.#chosen || this.#canvas.state.gesture === "move" || this.#canvas.state.gesture === "resize") {
      layer.replaceChildren();
      return;
    }
    const space = layer.getBoundingClientRect();
    const scale = space.width / this.#canvas.view.width || 1;
    const doc = layer.ownerDocument;
    const svg = doc.createElementNS(SVG, "svg");
    svg.setAttribute("class", "pg-part-outline");
    const marks = this.#marks(this.#chosen.id, this.#chosen.part);
    for (const kind of ["halo", "line"] as const)
      for (const mark of marks) {
        const matrix = mark.getScreenCTM?.();
        const copy = mark.cloneNode() as SVGGraphicsElement;
        // A line without a fill shows its halo and the accent on both sides of its own color.
        const open = mark.localName === "line" || mark.getAttribute("fill") === "none";
        const width = open ? Number(mark.getAttribute("stroke-width") ?? 1) * (matrix?.a ?? 1) : 0;
        for (const name of ["data-part", "id", "stroke-dasharray", "opacity", "stroke-opacity", "style"]) copy.removeAttribute(name);
        copy.setAttribute("class", `pg-part-${kind}`);
        copy.setAttribute("fill", "none");
        copy.style.strokeWidth = `${width + (kind === "halo" ? 4 : 2)}px`;
        if (matrix)
          copy.setAttribute(
            "transform",
            `matrix(${[matrix.a, matrix.b, matrix.c, matrix.d, matrix.e - space.left, matrix.f - space.top]
              .map((value) => value / scale)
              .join(" ")})`,
          );
        svg.append(copy);
        if (kind === "line" && open) {
          const own = mark.cloneNode() as SVGGraphicsElement;
          own.removeAttribute("data-part");
          if (copy.hasAttribute("transform")) own.setAttribute("transform", copy.getAttribute("transform")!);
          svg.append(own);
        }
      }
    layer.replaceChildren(svg);
  }

  readonly #down = (event: PointerEvent): void => {
    this.#press = undefined;
    const { selection, mode, brush } = this.#canvas.state;
    const [id] = selection;
    if (id === undefined || selection.length > 1 || mode.kind !== "select" || brush || event.button !== 0) return;
    if (event.shiftKey || event.ctrlKey || event.metaKey || event.altKey) return;
    if (!drawn(this.#canvas, id)?.contains(event.target as Node)) return;
    this.#press = { id, pointerId: event.pointerId, x: event.clientX, y: event.clientY };
  };

  readonly #cancel = (): void => {
    this.#press = undefined;
  };

  readonly #up = (event: PointerEvent): void => {
    const press = this.#press;
    this.#press = undefined;
    if (press?.pointerId !== event.pointerId) return;
    if (Math.hypot(event.clientX - press.x, event.clientY - press.y) >= DRAG_THRESHOLD[event.pointerType === "touch" ? "touch" : "mouse"])
      return;
    const root = drawn(this.#canvas, press.id);
    const part = root ? partAt(root, press.x, press.y) : undefined;
    this.#choose(part === undefined ? undefined : { id: press.id, part });
  };
}

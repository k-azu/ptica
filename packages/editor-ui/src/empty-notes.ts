// Says in the place of an element why it shows nothing, such as a chart without values, and what to do. The slide itself,
// a presentation and the exported files do not have it.
import type { SlideCanvas } from "@ptica/canvas";
import type { CustomElement } from "@ptica/core";
import { findSurface, locateElement, type SlideElement } from "@ptica/core/app-api";

/** What a drawing depends on. The document shares what did not change, so the data is the same object. */
const drawing = ({ data, frame }: CustomElement) => [data, frame.cx, frame.cy];

export class EmptyNotes {
  readonly #canvas: SlideCanvas;
  readonly #layer: HTMLElement;
  readonly #reason: (element: SlideElement, error: unknown) => string | undefined;
  /** What the renderers reported, each with the drawing that it is about. */
  readonly #failures = new Map<string, { readonly drawn: readonly unknown[]; readonly error: unknown }>();
  constructor(canvas: SlideCanvas, layer: HTMLElement, reason: (element: SlideElement, error: unknown) => string | undefined) {
    this.#canvas = canvas;
    this.#layer = layer;
    this.#reason = reason;
  }

  /** A renderer could not draw an element. It can say so while the canvas draws, and long after. */
  failed(id: string, error: unknown): void {
    const element = locateElement(this.#canvas.shownDeck(), id)?.element;
    if (element?.type !== "custom") return;
    this.#failures.set(id, { drawn: drawing(element), error });
    queueMicrotask(() => this.#layer.isConnected && this.update());
  }

  #error(element: SlideElement): unknown {
    const failure = element.type === "custom" ? this.#failures.get(element.id) : undefined;
    return failure && drawing(element as CustomElement).every((value, i) => value === failure.drawn[i]) ? failure.error : undefined;
  }

  /** The canvas drew the slide, or its zoom changed. */
  update(): void {
    const { view, state } = this.#canvas;
    const deck = this.#canvas.shownDeck();
    const found: [string, string][] = [];
    const look = (elements: readonly SlideElement[]) => {
      for (const element of elements) {
        if (element.type === "group") look(element.children);
        const reason = this.#reason(element, this.#error(element));
        if (reason) found.push([element.id, reason]);
      }
    };
    if (state.gesture !== "move" && state.gesture !== "resize") look(findSurface(deck, state.slideId ?? "")?.elements ?? []);
    if (!found.length && !this.#layer.childElementCount) return;
    const space = this.#layer.parentElement!.getBoundingClientRect();
    const scale = space.width / view.width || 1;
    this.#layer.replaceChildren(
      ...found.flatMap(([id, reason]) => {
        const box = view.elementAnchor(id)?.getBoundingClientRect();
        if (!box) return [];
        const note = this.#layer.ownerDocument.createElement("div");
        note.className = "pg-empty-note";
        const text = this.#layer.ownerDocument.createElement("p");
        text.textContent = reason;
        note.append(text);
        // The layer grows with the slide, and the text keeps its size.
        Object.assign(note.style, {
          left: `${(box.left - space.left) / scale}px`,
          top: `${(box.top - space.top) / scale}px`,
          width: `${box.width}px`,
          height: `${box.height}px`,
          transform: `scale(${1 / scale})`,
        });
        return [note];
      }),
    );
  }
}

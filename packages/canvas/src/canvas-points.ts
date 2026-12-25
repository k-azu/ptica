// The points of a freeform while a person edits them: which one they work on, and what the keys, the pointer, the menu and
// the bubble do to it.
import { OperationError } from "@ptica/core/app-api";
import { locateElement, parentPointToFrame, type ShapeElement, slideSpace } from "@ptica/core/engine";
import type { ShapeHandle, ShapePoint, ShapePoints } from "./canvas-api.ts";
import type { CanvasHost } from "./canvas-host.ts";
import { COMMAND_NAMES } from "./command-names.ts";

type PointsHost = Pick<CanvasHost, "editor" | "model" | "options" | "batch" | "editStructure" | "choosePoint" | "editable">;

interface Edited {
  readonly shape: ShapeElement;
  readonly edits: ShapePoints;
  readonly points: readonly ShapeHandle[];
  readonly chosen: ShapePoint | null;
}

export class CanvasPoints {
  readonly #h: PointsHost;

  constructor(host: PointsHost) {
    this.#h = host;
  }

  #edited(): Edited | undefined {
    const h = this.#h;
    const { mode } = h.model;
    const { adjustments } = h.options;
    if (mode.kind !== "vertices" || !adjustments?.points) return undefined;
    const shape = locateElement(h.editor.drawingDeck(), mode.elementId)?.element;
    if (shape?.type !== "shape") return undefined;
    return { shape, edits: adjustments.points, points: adjustments.handles(shape), chosen: mode.point };
  }

  /** A handle that stands for a point or for the line or curve between two, or undefined for any other. */
  handle(id: { readonly kind: string; readonly index?: number } | undefined): ShapePoint | undefined {
    return this.#h.model.mode.kind === "vertices" && (id?.kind === "adjust" || id?.kind === "segment") && id.index !== undefined
      ? { kind: id.kind, index: id.index }
      : undefined;
  }

  /** Runs a change of the whole path. The number of the chosen point means another one when there are more or fewer afterwards. */
  keep(change: () => void): void {
    const count = () => this.#edited()?.points.length;
    const before = count();
    change();
    if (count() !== before) this.#h.choosePoint(null);
  }

  /** Puts a point on a line or curve, at a place in EMU on the slide or in its middle, and works on that point from then on. */
  add(segment: number, at?: { x: number; y: number }): void {
    const h = this.#h;
    const edited = this.#edited();
    if (!edited || !h.editable()) return;
    const { shape, edits } = edited;
    const { frame } = locateElement(slideSpace(h.editor.drawingDeck(), [shape.id]).deck, shape.id)!.element;
    const { version } = h.editor;
    h.batch(() => {
      let handle: number | undefined;
      h.editStructure(
        () => {
          const added = edits.add(shape, segment, at && parentPointToFrame(frame, at));
          handle = added.handle;
          return h.editor.storeDrawingOperations(added.operations);
        },
        { label: "点を足す" },
      );
      if (handle !== undefined && h.editor.version !== version) h.choosePoint({ kind: "adjust", index: handle });
    });
  }

  /** Why the chosen point cannot go, by the code of the refusal. */
  removeRefusal(): "no-point" | "points-needed" | undefined {
    const edited = this.#edited();
    if (!edited || !this.#anchor(edited)) return "no-point";
    return edited.edits.remove(edited.shape, edited.chosen!.index) ? undefined : "points-needed";
  }

  /** Takes the chosen point off the outline. */
  remove(): void {
    const h = this.#h;
    const { version } = h.editor;
    h.batch(() => {
      h.editStructure(
        () => {
          const refusal = this.removeRefusal();
          if (refusal === "no-point") throw new OperationError(refusal, "Choose a point of the freeform to remove.");
          if (refusal) throw new OperationError(refusal, "An open path needs two points, and a closed one three.");
          const { shape, edits, chosen } = this.#edited()!;
          return h.editor.storeDrawingOperations(edits.remove(shape, chosen!.index)!);
        },
        { label: COMMAND_NAMES["remove-point"] },
      );
      if (h.editor.version !== version) h.choosePoint(null);
    });
  }

  /** The curves that the chosen handle is about: itself, that of a control point, or those that meet in a point. */
  curves(): readonly number[] {
    const edited = this.#edited();
    if (!edited?.chosen) return [];
    const { shape, edits, chosen } = edited;
    const { index } = chosen;
    return edits
      .segments(shape)
      .filter((s) => s.curved && (chosen.kind === "segment" ? s.index === index : s.controls.includes(index) || s.ends.includes(index)))
      .map((segment) => segment.index);
  }

  /** Makes the curves of the chosen handle lines between their points. */
  straighten(): void {
    const h = this.#h;
    const edited = this.#edited();
    const curves = this.curves();
    if (!edited || !curves.length || !h.editable()) return;
    const anchors = () => this.#edited()?.points.filter((point) => !point.anchors) ?? [];
    const place = this.#anchor(edited) ? anchors().findIndex(({ index }) => index === edited.chosen!.index) : undefined;
    h.batch(() => {
      h.editStructure(
        () => {
          // The lines and curves keep their numbers, so each step works on what the one before it left.
          let { shape } = edited;
          for (const curve of curves) {
            const [operation] = edited.edits.straighten(shape, curve);
            if (operation?.type === "setElementProps") shape = { ...shape, ...(operation.props as Partial<ShapeElement>) };
          }
          return h.editor.storeDrawingOperations([
            { type: "setElementProps", elementId: shape.id, props: { customGeometry: shape.customGeometry! } },
          ]);
        },
        { label: COMMAND_NAMES["straighten-point"] },
      );
      // The control points went away, and the points after them have other numbers.
      const index = place === undefined ? curves[0]! : anchors()[place]?.index;
      h.choosePoint(index === undefined ? null : { kind: place === undefined ? "segment" : "adjust", index });
    });
  }

  /** What the Delete key does to the chosen handle. */
  delete(): void {
    const edited = this.#edited();
    if (edited?.chosen && !this.#anchor(edited)) this.straighten();
    else this.remove();
  }

  #anchor({ points, chosen }: Edited): boolean {
    return chosen?.kind === "adjust" && points.some((point) => point.index === chosen.index && !point.anchors);
  }
}

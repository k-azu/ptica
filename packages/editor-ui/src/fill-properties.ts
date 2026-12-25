// The fill of shapes, slides and cells: the field that shows it, and what the color popover offers for it.
import type { SlideCanvas } from "@ptica/canvas";
import {
  applyFillEdit,
  type Deck,
  type DrawingCapabilities,
  type Fill,
  isLineGeometry,
  type Operation,
  selectionFormat,
  setSelectionFill,
} from "@ptica/core/engine";
import { cssFill } from "@ptica/renderer/engine";
import { choiceGrid } from "./choice-grid.ts";
import { attachPaint, colorEdit, colorName, PAINT_KINDS, type PaintKind, type PaintSource } from "./color-field.ts";
import { convertFill, patternFields } from "./fill-kinds.ts";
import { type GradientStopState, gradientFields } from "./gradient-fields.ts";
import { iconToggle, propertyIcon } from "./icon-controls.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { type FieldOptions, PropertyFields } from "./property-fields.ts";
import { OPAQUE } from "./units.ts";

export const DEFAULT_SHAPE_FILL: Fill = { kind: "solid", color: { kind: "theme", value: "accent1" } };
export const DEFAULT_BACKGROUND: Fill = { kind: "solid", color: { kind: "theme", value: "lt1" } };
const FILL_KINDS: readonly PaintKind[] = ["none", "solid", "gradient", "pattern", "image"];

/**
 * A change of a fill, made from the fill as it is when the change applies. id names the element or the slide that has it.
 * A change of one kind of fill, such as the angle of a gradient, leaves a fill that became another kind as it is.
 */
type FillEdit = (fill: Fill, id: string) => Fill;

/** The edit that changes the fills of the elements that have one. */
export const fillEdit =
  (ids: readonly string[], edit: FillEdit) =>
  (deck: Deck): Operation[] =>
    selectionFormat(deck, ids).elements.flatMap((el) => {
      if (el.type !== "shape" || isLineGeometry(el.geometry)) return [];
      const fill = edit(el.fill, el.id);
      return fill === el.fill ? [] : [{ type: "setElementProps", elementId: el.id, props: { fill } }];
    });

/** What a fill looks like in a sample: a CSS background. */
export function sampleFill(canvas: SlideCanvas, deck: Deck, fill: Fill, size = 16): string {
  const asset = (id: string) => deck.assets.find((asset) => asset.id === id);
  const url = (id: string, embedded?: boolean) => {
    const image = asset(id);
    return image && canvas.view.renderOptions().resolveAssetUrl?.(image, embedded);
  };
  return cssFill(fill, deck.theme, size, size, 0.5, url, asset);
}

/** A fill that the person can change, and how. */
export interface FillTarget {
  /** The fill, or that of the first element when they differ. */
  readonly fill: Fill;
  readonly mixed?: boolean;
  /** With the theme of the slide. */
  readonly deck: Deck;
  readonly gradients: DrawingCapabilities["gradients"];
  readonly kinds: readonly PaintKind[];
  /** What a color replaces no fill with. */
  readonly initial: Fill;
  readonly css: string;
  readonly stop?: GradientStopState | undefined;
  apply(edit: FillEdit): void;
  /** Asks for a file, and fills with it. */
  chooseImage?(): void;
}

/** The fill that the elements have in common, or undefined when one of them has none to change. */
export function elementFill(
  canvas: SlideCanvas,
  deck: Deck,
  ids: readonly string[],
  edit: ApplyEdit,
  stop?: GradientStopState,
): FillTarget | undefined {
  const { elements, fill } = selectionFormat(deck, ids);
  if (!fill) return undefined;
  return {
    fill: fill.value,
    mixed: fill.mixed,
    deck,
    gradients: canvas.editor.drawingCapabilities.gradients,
    kinds: FILL_KINDS,
    initial: DEFAULT_SHAPE_FILL,
    css: sampleFill(canvas, deck, fill.value),
    stop,
    chooseImage: () => canvas.images.chooseFill(elements[0]!.frame, (next) => setSelectionFill(canvas.editor.drawingDeck(), ids, next)),
    apply: (change) => edit(fillEdit(ids, change), "塗りの変更"),
  };
}

/** What the color popover offers for a fill. */
export function fillSource(target: FillTarget): PaintSource {
  const { fill, mixed, kinds, initial, css } = target;
  return {
    kind: fill.kind,
    kinds,
    ...(fill.kind !== "none" && { css }),
    choose: (kind) => {
      if (kind === "image") target.chooseImage?.();
      // Fills that differ all become that of the first element.
      else
        target.apply((own) => {
          const from = mixed ? fill : own;
          return from.kind === "none" && kind !== "none" ? convertFill(initial, kind) : convertFill(from, kind);
        });
    },
    render: (host) => {
      const fields = new PropertyFields(host);
      if (fill.kind === "gradient") {
        const value = gradientFields(
          fields,
          fill,
          target.deck,
          target.gradients,
          (edit) => target.apply((own, id) => (own.kind === "gradient" ? edit(own, id) : own)),
          target.stop,
        );
        fields.onChange((event) => {
          const edit = value(event);
          target.apply((own, id) => (own.kind === "gradient" ? edit(own, id) : own));
        });
      } else if (fill.kind === "pattern") {
        const value = patternFields(fields, fill, target.deck, (edit) => target.apply((own) => (own.kind === "pattern" ? edit(own) : own)));
        fields.onChange((event) => {
          const edit = value(event);
          target.apply((own) => (own.kind === "pattern" ? edit(own) : own));
        });
      } else if (fill.kind === "image") imageFillFields(fields, fill, target);
    },
  };
}

/** The field of a fill, which opens the color popover. */
export function fillField(fields: PropertyFields, label: string, target: FillTarget, options: FieldOptions = {}): void {
  const { fill, mixed = false, deck } = target;
  const input = fields.color("fill", label, fill.kind === "solid" ? fill.color : undefined, deck.theme, { ...options, mixed });
  attachPaint(input, fillSource(target));
  fields.onChange((event) => {
    const edit = colorEdit(event, input);
    if (edit) target.apply((own) => applyFillEdit(own, edit));
  });
}

/** What a closed section says of the fills. */
export function fillSummary(fill: Fill, mixed: boolean, { theme }: Deck): string {
  if (mixed) return "混在";
  return fill.kind === "solid" ? colorName(fill.color, theme) : PAINT_KINDS[fill.kind];
}

type ImageFill = Extract<Fill, { kind: "image" }>;
type ImageTile = NonNullable<ImageFill["tile"]>;
const DEFAULT_TILE: ImageTile = { x: 0, y: 0, scaleX: 100000, scaleY: 100000, alignment: "tl", flip: "none" };
const TILE_CORNERS = [
  ["tl", "左上"],
  ["t", "上"],
  ["tr", "右上"],
  ["l", "左"],
  ["ctr", "中央"],
  ["r", "右"],
  ["bl", "左下"],
  ["b", "下"],
  ["br", "右下"],
] as const;

function imageFillFields(fields: PropertyFields, fill: ImageFill, target: FillTarget): void {
  const doc = fields.parent.ownerDocument;
  const change = (edit: (own: ImageFill) => ImageFill) => target.apply((own) => (own.kind === "image" ? edit(own) : own));
  const changeTile = (edit: (tile: ImageTile) => Partial<ImageTile>) =>
    change((own) => {
      const tile = own.tile ?? DEFAULT_TILE;
      return { ...own, tile: { ...tile, ...edit(tile) } };
    });
  if (target.chooseImage) fields.button("画像を選ぶ", () => target.chooseImage!());
  const { tile } = fill;
  fields.select(
    "imageTile",
    "置き方",
    [
      ["fill", "いっぱいに"],
      ["tile", "並べる"],
    ],
    tile ? "tile" : "fill",
  );
  if (tile) {
    fields.number("imageTileScale", "大きさ(%)", tile.scaleX, { unit: "percent", min: 1, caption: "大きさ" });
    fields.row("ずらす", () => {
      fields.number("imageTileX", "横にずらす(cm)", tile.x, { unit: "cm", caption: "横" });
      fields.number("imageTileY", "縦にずらす(cm)", tile.y, { unit: "cm", caption: "縦" });
    });
    fields.row("始める場所", () =>
      fields.append(
        choiceGrid(
          doc,
          "並べ始める場所",
          3,
          TILE_CORNERS.map(([alignment, name]) => ({
            label: `始める場所: ${name}`,
            checked: tile.alignment === alignment,
            dress: (cell) => cell.classList.add("pg-point"),
            choose: () => changeTile(() => ({ alignment })),
          })),
        ),
      ),
    );
    fields.row("反転", () => {
      for (const [key, label, axis] of [
        ["flipH", "1枚おきに左右反転", "x"],
        ["flipV", "1枚おきに上下反転", "y"],
      ] as const)
        iconToggle(fields.check(key, label, tile.flip.includes(axis)), propertyIcon(doc, key));
    });
  }
  fields.bar("imageAlpha", "不透明度(%)", fill.alpha ?? OPAQUE, { unit: "percent", min: 0, max: 100, caption: "不透明度" });
  fields.onChange(() => {
    const { dirty } = fields;
    if (dirty.has("imageTile")) {
      const tiled = fields.value("imageTile") === "tile";
      change(({ tile, ...own }) => (tiled ? { ...own, tile: tile ?? DEFAULT_TILE } : own));
    }
    if (dirty.has("imageAlpha")) change((own) => ({ ...own, alpha: fields.stored("imageAlpha") }));
    // One field changes both directions, and an image that is stretched stays so.
    if (dirty.has("imageTileScale"))
      changeTile((own) => {
        const scaleX = fields.stored("imageTileScale");
        return { scaleX, scaleY: Math.max(1, Math.round((own.scaleY * scaleX) / own.scaleX)) };
      });
    if (dirty.has("imageTileX")) changeTile(() => ({ x: fields.stored("imageTileX") }));
    if (dirty.has("imageTileY")) changeTile(() => ({ y: fields.stored("imageTileY") }));
    if (dirty.has("flipH") || dirty.has("flipV"))
      changeTile((own) => {
        const flips = (key: string, axis: string) => (dirty.has(key) ? fields.checked(key) : own.flip.includes(axis));
        return { flip: (`${flips("flipH", "x") ? "x" : ""}${flips("flipV", "y") ? "y" : ""}` || "none") as ImageTile["flip"] };
      });
    dirty.clear();
  });
}

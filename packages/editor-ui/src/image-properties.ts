// The picture of an image: which one, how it fills its frame, and the shape it is cut to.
import { COMMAND_NAMES, editFailed, type SlideCanvas } from "@ptica/canvas";
import { fitImage, type ImageElement, locateElement, type PresetGeometry } from "@ptica/core/engine";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { shapePicture } from "./shape-catalog.ts";
import { OPAQUE } from "./units.ts";

const IMAGE_SHAPES = [
  ["rect", "四角形"],
  ["roundRect", "角丸"],
  ["ellipse", "楕円"],
  ["triangle", "三角形"],
  ["diamond", "ひし形"],
] as const;
/** The shapes beyond the basic geometries, which only the Office drawing stores. */
const OFFICE_IMAGE_SHAPES = [...IMAGE_SHAPES, ["hexagon", "六角形"], ["star5", "星"], ["heart", "ハート"]] as const;

export function imageFields(parent: HTMLElement, canvas: SlideCanvas, image: ImageElement, edit: ApplyEdit): void {
  const { id } = image;
  const { mode } = canvas.state;
  const cropping = mode.kind === "crop" && mode.elementId === id;
  const fields = new PropertyFields(parent);
  fields.row("", () => {
    fields.button("差し替え", () => canvas.images.choose(id), "image").setAttribute("aria-label", COMMAND_NAMES["replace-image"]);
    fields.button(cropping ? "切り抜きを完了" : "切り抜き", () => {
      if (cropping) canvas.exitMode("crop");
      else canvas.startCropping(id);
    });
  });
  fields.row("枠に", () => {
    for (const [text, mode] of [
      ["全体を表示", "contain"],
      ["いっぱいに", "cover"],
    ] as const) {
      const label = COMMAND_NAMES[`${mode}-image`];
      fields.button(text, () => edit((deck) => fitImage(deck, id, mode), label)).setAttribute("aria-label", label);
    }
  });
  const shapes = canvas.editor.drawingCapabilities.geometries === "full" ? OFFICE_IMAGE_SHAPES : IMAGE_SHAPES;
  fields.select("imageGeometry", "切り抜く形", shapes, image.geometry ?? "rect", {
    unlisted: "その他",
    picture: (geometry, doc) => shapePicture(doc, geometry as PresetGeometry),
    columns: 4,
  });
  fields.bar("imageAlpha", "不透明度(%)", image.alpha ?? OPAQUE, { unit: "percent", min: 0, max: 100, caption: "不透明度" });
  fields.onChange(() => {
    if (fields.dirty.has("imageAlpha")) {
      const alpha = fields.stored("imageAlpha");
      edit(() => [{ type: "setElementProps", elementId: id, props: { alpha: alpha === OPAQUE ? null : alpha } }], "画像の不透明度");
      return;
    }
    const geometry = fields.value("imageGeometry") as PresetGeometry;
    edit(
      () => [{ type: "setElementProps", elementId: id, props: { geometry: geometry === "rect" ? null : geometry, adjustments: null } }],
      "画像の切り抜き",
    );
  });
  if (cropping) cropFields(parent, canvas, image);
}

const SIDES = [
  ["left", "左"],
  ["right", "右"],
  ["top", "上"],
  ["bottom", "下"],
] as const;

/** How much of each side is cut off, while the person crops. */
function cropFields(parent: HTMLElement, canvas: SlideCanvas, { id, crop }: ImageElement): void {
  const fields = new PropertyFields(parent);
  for (const [name, sides] of [
    ["左右を切る", SIDES.slice(0, 2)],
    ["上下を切る", SIDES.slice(2)],
  ] as const)
    fields.row(name, () => {
      for (const [side, label] of sides) fields.number(side, `${label}の切り抜き(%)`, crop[side], { unit: "percent", caption: label });
    });
  fields.onChange(() => {
    const image = locateElement(canvas.editor.drawingDeck(), id)?.element;
    if (image?.type !== "image") return;
    const next = { ...image.crop };
    for (const [side] of SIDES) if (fields.dirty.has(side)) next[side] = fields.stored(side);
    try {
      canvas.images.setLayout(id, image.frame.cx, next);
    } catch (error) {
      canvas.showFailure(editFailed("画像の切り抜き"), error);
    }
  });
}

import {
  applyOperation,
  type Deck,
  degrees,
  type FlowLayout,
  imageSource,
  locateElement,
  type Operation,
  points,
  setParagraphStyle,
  setPlainText,
  setTextStyle,
  type TextStyle,
  visibleImageSize,
} from "@ptica/core/engine";
import type { Static } from "typebox";
import { appearanceProps, contentColor, contentFonts, paragraphProps, textPlacementProps } from "./content-format.ts";
import { cropPlacement } from "./image-crop.ts";
import type { UpdateContent } from "./layout.ts";
import { editError } from "./tool-error.ts";

/** 作成と同じ単位・書式名で編集し、配置下の寸法変更は制約にも反映する。 */
export function updateContent(deck: Deck, edit: Static<typeof UpdateContent>): Operation[] {
  const loc = locateElement(deck, edit.elementId);
  if (!loc) throw editError("not-found", "Element not found.");
  if (loc.parentId !== null || (loc.element.type !== "shape" && loc.element.type !== "image" && loc.element.type !== "custom"))
    throw editError(
      "invalid-target",
      "updateContent targets top-level shapes, images, or custom elements. Use the dedicated commands for tables and groups.",
    );
  // 独自要素の内容は拡張のCommandで変える。ここでは枠の変更を受け付ける。
  const extra = Object.keys(edit).filter((key) => !["type", "elementId", "x", "y", "width", "height", "rotation"].includes(key));
  if (loc.element.type === "custom" && extra.length)
    throw editError(
      "invalid-edit",
      `updateContent changes the frame of a custom element. To edit ${extra.join(", ")}, read custom.data by elementId, update it, and pass the complete data to setCustomData or use a registered extension command.`,
    );
  const operations: Operation[] = [];
  let working = deck;
  const append = (ops: Operation[]) => {
    for (const op of ops) {
      working = applyOperation(working, op).deck;
      operations.push(op);
    }
  };
  if (edit.text !== undefined) append(setPlainText(working, { elementId: edit.elementId }, edit.text));
  const style: Partial<TextStyle> = {};
  const fontSize = edit.fontSize ?? (edit.style === "title" ? 32 : edit.style === "body" ? 20 : edit.style === "caption" ? 14 : undefined);
  if (fontSize !== undefined) style.size = Math.round(fontSize * 100);
  if (edit.bold !== undefined) style.bold = edit.bold;
  if (edit.color !== undefined) style.color = contentColor(edit.color);
  if (edit.fontFamily !== undefined) style.fonts = contentFonts(edit.fontFamily);
  if (Object.keys(style).length) append(setTextStyle(working, { elementId: edit.elementId }, style));
  const paragraph = paragraphProps(edit);
  if (Object.keys(paragraph).length) append(setParagraphStyle(working, { elementId: edit.elementId }, paragraph));
  if (edit.wrap !== undefined || edit.autofit !== undefined || edit.verticalAlign !== undefined || edit.insets !== undefined)
    append([
      {
        type: "setTextBodyProps",
        elementId: edit.elementId,
        props: {
          ...textPlacementProps(
            edit,
            loc.element.type === "shape" && loc.element.text ? loc.element.text.insets : { top: 0, right: 0, bottom: 0, left: 0 },
          ),
          ...(edit.wrap !== undefined ? { wrap: edit.wrap } : {}),
          ...(edit.autofit !== undefined ? { autofit: { kind: edit.autofit } } : {}),
        },
      },
    ]);
  const appearance = appearanceProps(edit, loc.element.type === "custom" ? undefined : loc.element.line);
  if (Object.keys(appearance).length) append([{ type: "setElementProps", elementId: edit.elementId, props: appearance }]);
  const { frame: previousFrame } = loc.element;
  const rot = edit.rotation === undefined ? previousFrame.rot : degrees(edit.rotation % 360);
  const image = loc.element.type === "image" ? loc.element : undefined;
  if (edit.crop !== undefined && !image) throw editError("invalid-target", "Only images support crop.");
  if (image && (edit.crop !== undefined || (edit.width === undefined) !== (edit.height === undefined))) {
    // 画像は縦横比を保つ。cropで表示範囲を変えるか、幅・高さの一方だけを変えたときは、見えている範囲の比で枠を決める。
    const asset = imageSource(working, image);
    if (!asset) throw editError("not-found", "Image is not registered.");
    const region =
      edit.crop ??
      (() => {
        const size = visibleImageSize(asset, image.crop);
        return {
          x: (asset.pixelWidth * image.crop.left) / 100000,
          y: (asset.pixelHeight * image.crop.top) / 100000,
          width: size.pixelWidth,
          height: size.pixelHeight,
        };
      })();
    const f = image.frame;
    const both = edit.width === undefined && edit.height === undefined;
    const fit = cropPlacement(asset, region, {
      x: edit.x !== undefined ? points(edit.x) : f.x,
      y: edit.y !== undefined ? points(edit.y) : f.y,
      ...(edit.width !== undefined ? { width: points(edit.width) } : both ? { width: f.cx } : {}),
      ...(edit.height !== undefined ? { height: points(edit.height) } : both ? { height: f.cy } : {}),
    });
    append([
      {
        type: "setElementProps",
        elementId: edit.elementId,
        props: { frame: { ...f, ...fit.frame, rot, flipH: f.flipH, flipV: f.flipV }, crop: fit.crop },
      },
    ]);
  } else if ([edit.x, edit.y, edit.width, edit.height, edit.rotation].some((n) => n !== undefined)) {
    const frame = { ...previousFrame, rot };
    if (edit.x !== undefined) frame.x = points(edit.x);
    if (edit.y !== undefined) frame.y = points(edit.y);
    if (edit.width !== undefined) frame.cx = points(edit.width);
    if (edit.height !== undefined) frame.cy = points(edit.height);
    const slide = working.slides.find(({ id }) => id === loc.surface.id)!;
    let managed = false;
    const patch = (node: FlowLayout): FlowLayout => {
      if (node.type !== "element") return { ...node, children: node.children.map(patch) };
      if (node.elementId !== edit.elementId) return node;
      managed = true;
      return {
        ...node,
        ...(edit.width !== undefined ? { width: frame.cx } : {}),
        ...(edit.height !== undefined ? { height: frame.cy } : {}),
      };
    };
    const positionOmitted = edit.x === undefined && edit.y === undefined;
    const resized = edit.width !== undefined || edit.height !== undefined;
    const layout = positionOmitted && resized && slide.layout ? patch(slide.layout) : undefined;
    if (managed && layout) append([{ type: "setSlideProps", slideId: slide.id, props: { layout } }]);
    append([
      {
        type: "setElementProps",
        elementId: edit.elementId,
        props: { frame },
        ...(managed || (positionOmitted && !resized) ? { preserveLayout: true } : {}),
      },
    ]);
  }
  if (!operations.length) throw editError("invalid-edit", "Specify text, formatting, or frame changes.");
  return operations;
}

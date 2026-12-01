import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Frame, ImageAsset, ImageElement } from "./drawing-view.ts";

/** 縦横比を保ち、全体を枠内に収めるか、中央で切り取って枠を埋める。 */
export function imagePlacement(
  frame: Frame,
  asset: Pick<ImageAsset, "pixelWidth" | "pixelHeight">,
  mode: "contain" | "cover",
): Pick<ImageElement, "frame" | "crop"> {
  const { pixelWidth: width, pixelHeight: height } = asset;
  if (![width, height, frame.cx, frame.cy].every((v) => Number.isFinite(v) && v > 0))
    throw new OperationError("invalid-size", "Image and frame dimensions must be positive.");
  const crop = { left: 0, right: 0, top: 0, bottom: 0 };
  const ratio = width / height;
  if (mode === "contain") {
    const scale = Math.min(frame.cx / width, frame.cy / height);
    const cx = Math.max(1, Math.round(width * scale)),
      cy = Math.max(1, Math.round(height * scale));
    return {
      frame: { ...frame, x: Math.round(frame.x + (frame.cx - cx) / 2), y: Math.round(frame.y + (frame.cy - cy) / 2), cx, cy },
      crop,
    };
  }
  if (ratio > frame.cx / frame.cy) crop.left = crop.right = Math.min(49999, Math.round((1 - frame.cx / frame.cy / ratio) * 50000));
  else crop.top = crop.bottom = Math.min(49999, Math.round((1 - (frame.cy / frame.cx) * ratio) * 50000));
  return { frame, crop };
}

/** 切り抜き後に見えている範囲の寸法（px）。縦横比を保って配置し直すときに元画像の代わりに使う。 */
export function visibleImageSize(
  asset: Pick<ImageAsset, "pixelWidth" | "pixelHeight">,
  crop: ImageElement["crop"],
): Pick<ImageAsset, "pixelWidth" | "pixelHeight"> {
  const keep = (a: number, b: number) => Math.max(1e-6, 1 - (a + b) / 100000);
  return { pixelWidth: asset.pixelWidth * keep(crop.left, crop.right), pixelHeight: asset.pixelHeight * keep(crop.top, crop.bottom) };
}
export const hasImageCrop = (crop: ImageElement["crop"]) => crop.left !== 0 || crop.right !== 0 || crop.top !== 0 || crop.bottom !== 0;

/**
 * 画像の寸法と切り抜き・範囲指定の基準にする画像。SVG原本があれば原本、なければ表示する画像。
 * 代替PNGは原本から縦横比を保って作るので比は同じだが、pxの単位をLLMや検査と揃えるため原本を基準にする。
 */
export function imageSource(deck: Deck, image: Pick<ImageElement, "assetId" | "vectorAssetId">): ImageAsset | undefined {
  const vector = image.vectorAssetId === undefined ? undefined : deck.assets.find((a) => a.id === image.vectorAssetId);
  return vector ?? deck.assets.find((a) => a.id === image.assetId);
}

export function fitImage(deck: Deck, id: string, mode: "contain" | "cover"): Operation[] {
  const image = locateElement(deck, id)?.element;
  if (image?.type !== "image") throw new OperationError("invalid-target", "Image not found.");
  const asset = imageSource(deck, image)!;
  return [{ type: "setElementProps", elementId: id, props: imagePlacement(image.frame, asset, mode) }];
}

/** 枠と切り取り範囲の相対位置を回転・反転に合わせて更新する。 */
function shiftedFrame(frame: Frame, x: number, y: number, cx: number, cy: number): Frame {
  const dx = (x + (cx - frame.cx) / 2) * (frame.flipH ? -1 : 1);
  const dy = (y + (cy - frame.cy) / 2) * (frame.flipV ? -1 : 1);
  const rad = ((frame.rot / 60000) * Math.PI) / 180;
  return {
    ...frame,
    x: Math.round(frame.x + frame.cx / 2 + dx * Math.cos(rad) - dy * Math.sin(rad) - cx / 2),
    y: Math.round(frame.y + frame.cy / 2 + dx * Math.sin(rad) + dy * Math.cos(rad) - cy / 2),
    cx,
    cy,
  };
}

/** ローカル座標での角の移動量（EMU）。対角を固定し、縦横比を保つ。 */
export function resizeImage(
  image: Pick<ImageElement, "id" | "frame">,
  corner: "nw" | "ne" | "sw" | "se",
  dx: number,
  dy: number,
): Operation[] {
  const f = image.frame,
    sx = corner.includes("w") ? -1 : 1,
    sy = corner.includes("n") ? -1 : 1;
  const factor = Math.max(1 / Math.min(f.cx, f.cy), 1 + (sx * dx * f.cx + sy * dy * f.cy) / (f.cx * f.cx + f.cy * f.cy));
  const cx = Math.max(1, Math.round(f.cx * factor)),
    cy = Math.max(1, Math.round(f.cy * factor));
  return [
    {
      type: "setElementProps",
      elementId: image.id,
      props: { frame: shiftedFrame(f, sx < 0 ? f.cx - cx : 0, sy < 0 ? f.cy - cy : 0, cx, cy) },
    },
  ];
}

/** 切り取り辺を移動する。表示部分の拡大率を保ち、元画像の範囲内で枠を伸縮する。 */
export function cropImageEdge(image: ImageElement, edge: keyof ImageElement["crop"], delta: number): Operation[] {
  const crop = { ...image.crop },
    f = image.frame;
  const horizontal = edge === "left" || edge === "right";
  const before = horizontal ? "left" : "top",
    after = horizontal ? "right" : "bottom";
  const size = horizontal ? f.cx : f.cy;
  const full = (size * 100000) / (100000 - crop[before] - crop[after]);
  const old = crop[edge];
  crop[edge] = Math.max(
    Math.min(0, old),
    Math.min(
      2147483647,
      99999 - crop[edge === before ? after : before],
      Math.round(old + (delta / full) * 100000 * (edge === before ? 1 : -1)),
    ),
  );
  const start = ((crop[before] - image.crop[before]) * full) / 100000;
  const extent = Math.max(1, Math.round(((100000 - crop[before] - crop[after]) * full) / 100000));
  return [
    {
      type: "setElementProps",
      elementId: image.id,
      props: {
        crop,
        frame: shiftedFrame(f, horizontal ? start : 0, horizontal ? 0 : start, horizontal ? extent : f.cx, horizontal ? f.cy : extent),
      },
    },
  ];
}

/** 切り取り枠を保ったまま元画像を移動する。既存の画像外余白を保てる範囲で移動し、新たな余白は広げない。 */
export function panImageCrop(image: ImageElement, dx: number, dy: number): Operation[] {
  const crop = { ...image.crop };
  const horizontal = crop.left + crop.right,
    vertical = crop.top + crop.bottom;
  const pan = (old: number, total: number, delta: number, extent: number) => {
    const lower = Math.max(-2147483648, total - 2147483647, Math.min(0, total, old));
    const upper = Math.min(2147483647, total + 2147483648, Math.max(0, total, old));
    return Math.max(lower, Math.min(upper, Math.round(old - (delta / extent) * (100000 - total))));
  };
  crop.left = pan(crop.left, horizontal, dx, image.frame.cx);
  crop.right = horizontal - crop.left;
  crop.top = pan(crop.top, vertical, dy, image.frame.cy);
  crop.bottom = vertical - crop.top;
  return [{ type: "setElementProps", elementId: image.id, props: { crop } }];
}

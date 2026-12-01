// 元画像のpx範囲で切り抜き、表示する範囲の縦横比を保って枠へ収める。
// OOXMLのsrcRect（上下左右を削る割合、1/100000）へ換算する。LLMは割合を計算しなくてよい。
import { OperationError } from "@ptica/core/engine";
import type { Frame, ImageAsset, ImageElement } from "@ptica/core/schema";
import { type Static, Type } from "typebox";

const px = (description: string) => Type.Number({ minimum: 0, maximum: 1000000, description });
export const ImageCropInput = Type.Object(
  {
    x: px("Left crop edge in original image pixels"),
    y: px("Top crop edge in original image pixels"),
    width: Type.Number({ exclusiveMinimum: 0, maximum: 1000000, description: "Crop width in original image pixels" }),
    height: Type.Number({ exclusiveMinimum: 0, maximum: 1000000, description: "Crop height in original image pixels" }),
  },
  {
    additionalProperties: false,
    description:
      "Visible region in original pixels from the top-left corner. Fit it proportionally in the frame. When supplying only width or height, the other dimension is calculated automatically.",
  },
);
export type ImageCropInput = Static<typeof ImageCropInput>;

/**
 * 切り抜き範囲を、指定した枠に縦横比を保って収める。width・heightの片方が未指定なら範囲の縦横比から決める。
 * 両方とも指定されたときは枠の中央に収める（はみ出さない）。
 */
export function cropPlacement(
  asset: Pick<ImageAsset, "pixelWidth" | "pixelHeight">,
  crop: ImageCropInput,
  box: { x: number; y: number; width?: number; height?: number },
): Pick<ImageElement, "frame" | "crop"> {
  const { pixelWidth: W, pixelHeight: H } = asset;
  if (crop.x + crop.width > W + 0.5 || crop.y + crop.height > H + 0.5)
    throw new OperationError("invalid-crop", `The crop exceeds the original image (${W}×${H}px).`);
  const ratio = crop.width / crop.height;
  let width = box.width,
    height = box.height;
  if (width === undefined && height === undefined) throw new OperationError("invalid-size", "Supply image width or height.");
  if (width === undefined) width = Math.max(1, Math.round(height! * ratio));
  if (height === undefined) height = Math.max(1, Math.round(width / ratio));
  const scale = Math.min(width / crop.width, height / crop.height);
  const cx = Math.max(1, Math.round(crop.width * scale)),
    cy = Math.max(1, Math.round(crop.height * scale));
  const frame: Frame = {
    x: Math.round(box.x + (width - cx) / 2),
    y: Math.round(box.y + (height - cy) / 2),
    cx,
    cy,
    rot: 0,
    flipH: false,
    flipV: false,
  };
  const share = (n: number, total: number) => Math.max(0, Math.round((n / total) * 100000));
  return {
    frame,
    crop: {
      left: share(crop.x, W),
      top: share(crop.y, H),
      right: share(W - crop.x - crop.width, W),
      bottom: share(H - crop.y - crop.height, H),
    },
  };
}

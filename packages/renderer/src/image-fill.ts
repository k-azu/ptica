import type { Fill, ImageAsset } from "@ptica/core/engine";

type ImageFill = Extract<Fill, { kind: "image" }>;
const escaped = (value: string) => value.replaceAll("&", "&amp;").replaceAll('"', "&quot;").replaceAll("<", "&lt;");

/** 図形・背景・セルで同じ画像の切り取り、透明度、反転タイルを描く。pixelScaleは96dpiの1画素の表示寸法。 */
export function imageFillTile(
  fill: ImageFill,
  url: string,
  asset: Pick<ImageAsset, "pixelWidth" | "pixelHeight">,
  width: number,
  height: number,
  pixelScale: number,
): { svg: string; x: number; y: number; width: number; height: number } {
  const crop = fill.crop,
    tile = fill.tile;
  const usableX = 1 - (crop.left + crop.right) / 100000;
  const usableY = 1 - (crop.top + crop.bottom) / 100000;
  if (usableX <= 0 || usableY <= 0) {
    return {
      svg: `<svg xmlns="http://www.w3.org/2000/svg" width="0" height="0" viewBox="0 0 0 0"></svg>`,
      x: 0,
      y: 0,
      width: 0,
      height: 0,
    };
  }
  const w = tile ? (asset.pixelWidth * usableX * pixelScale * tile.scaleX) / 100000 : width;
  const h = tile ? (asset.pixelHeight * usableY * pixelScale * tile.scaleY) / 100000 : height;
  const flipX = tile?.flip.includes("x") ?? false,
    flipY = tile?.flip.includes("y") ?? false;
  const columns = flipX ? 2 : 1,
    rows = flipY ? 2 : 1;
  const fullW = w / usableX,
    fullH = h / usableY;
  const images: string[] = [];
  for (let row = 0; row < rows; row++)
    for (let column = 0; column < columns; column++) {
      const mirrorX = column === 1,
        mirrorY = row === 1;
      images.push(
        `<g transform="translate(${column * w + (mirrorX ? w : 0)} ${row * h + (mirrorY ? h : 0)}) scale(${mirrorX ? -1 : 1} ${mirrorY ? -1 : 1})"><svg width="${w}" height="${h}" overflow="hidden"><image href="${escaped(url)}" x="${(-crop.left / 100000) * fullW}" y="${(-crop.top / 100000) * fullH}" width="${fullW}" height="${fullH}" opacity="${(fill.alpha ?? 100000) / 100000}" preserveAspectRatio="none"/></svg></g>`,
      );
    }
  const align = tile?.alignment ?? "tl";
  const horizontal = ["tr", "r", "br"].includes(align) ? 1 : ["t", "ctr", "b"].includes(align) ? 0.5 : 0;
  const vertical = ["bl", "b", "br"].includes(align) ? 1 : ["l", "ctr", "r"].includes(align) ? 0.5 : 0;
  return {
    svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${w * columns}" height="${h * rows}" viewBox="0 0 ${w * columns} ${h * rows}">${images.join("")}</svg>`,
    x: tile ? (width - w) * horizontal + (tile.x / 9525) * pixelScale : 0,
    y: tile ? (height - h) * vertical + (tile.y / 9525) * pixelScale : 0,
    width: w * columns,
    height: h * rows,
  };
}

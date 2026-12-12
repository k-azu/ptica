import type { ImageAsset } from "@ptica/core/app-api";

/** SVGの代替画像の長辺（px）の範囲。PowerPointの古い版とサムネイルが使うので、拡大しても粗くならない大きさにする。 */
const SVG_RASTER_MIN = 1024;
const SVG_RASTER_MAX = 2048;

const isSvg = (bytes: Uint8Array) =>
  /^\s*(<\?xml[^>]*>\s*)?(<!--[\s\S]*?-->\s*)*(<!DOCTYPE[^>]*>\s*)?<svg[\s>]/i.test(new TextDecoder().decode(bytes.subarray(0, 4096)));

/** 属性の幅・高さ、なければ viewBox を寸法にする。単位付きは数として読む（比率にだけ使う）。 */
function svgSize(bytes: Uint8Array, doc: Document): { width: number; height: number } {
  const root = new doc.defaultView!.DOMParser().parseFromString(new TextDecoder().decode(bytes), "image/svg+xml").documentElement;
  if (root.localName !== "svg") throw new Error("Cannot read the SVG.");
  const length = (name: string) => {
    const value = root.getAttribute(name) ?? "";
    return /%\s*$/.test(value) ? Number.NaN : Number.parseFloat(value);
  };
  const box = (root.getAttribute("viewBox") ?? "")
    .trim()
    .split(/[\s,]+/)
    .map(Number);
  const width = length("width") || box[2]!,
    height = length("height") || box[3]!;
  if (!(width > 0) || !(height > 0)) throw new Error("Cannot determine SVG dimensions.");
  return { width: Math.max(1, Math.round(width)), height: Math.max(1, Math.round(height)) };
}

/**
 * 拡張子や申告されたMIMEではなく、ファイルの内容とブラウザの復号結果を確認する。
 * SVGは保存済みの文書の確認だけで受け付ける。新しく挿入する画像は readInsertableImage を使う。
 */
export async function readImageFile(file: File, doc: Document, options: { allowSvg?: boolean } = {}) {
  return decodeImage(file, doc, options.allowSvg ?? false);
}

async function decodeImage(file: File, doc: Document, allowSvg: boolean, validateSvg?: (bytes: Uint8Array) => void) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  let mimeType: ImageAsset["mimeType"];
  if ([137, 80, 78, 71, 13, 10, 26, 10].every((b, i) => bytes[i] === b)) mimeType = "image/png";
  else if (bytes[0] === 255 && bytes[1] === 216 && bytes[2] === 255) mimeType = "image/jpeg";
  else if (["GIF87a", "GIF89a"].includes(String.fromCharCode(...bytes.slice(0, 6)))) mimeType = "image/gif";
  else if (allowSvg && isSvg(bytes)) mimeType = "image/svg+xml";
  else throw new Error(allowSvg ? "Select a PNG, JPEG, GIF, or SVG image." : "Select a PNG, JPEG, or GIF image.");
  if (mimeType === "image/svg+xml") validateSvg?.(bytes);
  const url = URL.createObjectURL(new Blob([bytes], { type: mimeType }));
  const image = doc.createElement("img");
  try {
    image.src = url;
    await image.decode();
    if (mimeType === "image/svg+xml") {
      const size = svgSize(bytes, doc);
      return { bytes, mimeType, pixelWidth: size.width, pixelHeight: size.height };
    }
    if (!image.naturalWidth || !image.naturalHeight) throw new Error("Cannot determine image dimensions.");
    return { bytes, mimeType, pixelWidth: image.naturalWidth, pixelHeight: image.naturalHeight };
  } catch {
    throw new Error("Cannot read the image. Check the file for corruption.");
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** 保存された画像が文書の情報と一致するか。SVGの寸法は取り込み元の代替画像に合わせてあるので、形式だけを比べる。 */
export function imageMatchesAsset(
  image: Pick<ImageAsset, "mimeType" | "pixelWidth" | "pixelHeight">,
  asset: Pick<ImageAsset, "mimeType" | "pixelWidth" | "pixelHeight">,
): boolean {
  if (image.mimeType !== asset.mimeType) return false;
  return asset.mimeType === "image/svg+xml" || (image.pixelWidth === asset.pixelWidth && image.pixelHeight === asset.pixelHeight);
}

async function rasterizeSvg(bytes: Uint8Array, size: { width: number; height: number }, doc: Document): Promise<Uint8Array> {
  const scale = Math.min(SVG_RASTER_MAX, Math.max(SVG_RASTER_MIN, Math.max(size.width, size.height))) / Math.max(size.width, size.height);
  const width = Math.max(1, Math.round(size.width * scale)),
    height = Math.max(1, Math.round(size.height * scale));
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  const image = doc.createElement("img");
  image.src = `data:image/svg+xml;base64,${btoa(binary)}`;
  await image.decode();
  const canvas = doc.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d");
  if (!context) throw new Error("Image conversion failed.");
  context.drawImage(image, 0, 0, width, height);
  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/png"));
  if (!blob) throw new Error("Image conversion failed.");
  return new Uint8Array(await blob.arrayBuffer());
}

/** 挿入する画像を読む。SVGは代替のPNGを作り、vector に元のSVGを添える。 */
export async function readInsertableImage(file: File, doc: Document, validateSvg?: (bytes: Uint8Array) => void) {
  const image = await decodeImage(file, doc, true, validateSvg);
  if (image.mimeType !== "image/svg+xml") return { ...image, vector: undefined };
  const bytes = await rasterizeSvg(image.bytes, { width: image.pixelWidth, height: image.pixelHeight }, doc);
  const ratio = image.pixelWidth / image.pixelHeight;
  const long = Math.min(SVG_RASTER_MAX, Math.max(SVG_RASTER_MIN, Math.max(image.pixelWidth, image.pixelHeight)));
  return {
    bytes,
    mimeType: "image/png" as const,
    pixelWidth: Math.max(1, Math.round(ratio >= 1 ? long : long * ratio)),
    pixelHeight: Math.max(1, Math.round(ratio >= 1 ? long / ratio : long)),
    vector: image,
  };
}

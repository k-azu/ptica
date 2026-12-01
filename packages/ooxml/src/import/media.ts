import type { ImageAsset } from "@ptica/core/engine";
import { PptxImportError } from "./diagnostics.ts";

/** 画像の画素は復号せず、寸法ヘッダーのみ読む。 */
export function imageHeader(bytes: Uint8Array): Pick<ImageAsset, "mimeType" | "pixelWidth" | "pixelHeight"> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let width = 0,
    height = 0,
    mime: ImageAsset["mimeType"] = "image/png";
  if (
    bytes.length >= 33 &&
    [137, 80, 78, 71, 13, 10, 26, 10].every((v, i) => bytes[i] === v) &&
    view.getUint32(8) === 13 &&
    view.getUint32(12) === 0x49484452
  ) {
    width = view.getUint32(16);
    height = view.getUint32(20);
  } else if (bytes.length >= 4 && bytes[0] === 255 && bytes[1] === 216) {
    mime = "image/jpeg";
    for (let offset = 2; offset < bytes.length; ) {
      if (bytes[offset++] !== 255) break;
      while (bytes[offset] === 255) offset++;
      const marker = bytes[offset++];
      if (marker === undefined || marker === 217 || marker === 218) break;
      if (marker === 1 || (marker >= 208 && marker <= 215)) continue;
      if (offset + 2 > bytes.length) break;
      const length = view.getUint16(offset);
      if (length < 2 || offset + length > bytes.length) break;
      if ([192, 193, 194, 195, 197, 198, 199, 201, 202, 203, 205, 206, 207].includes(marker)) {
        if (length < 8) break;
        height = view.getUint16(offset + 3);
        width = view.getUint16(offset + 5);
        break;
      }
      offset += length;
    }
  } else if (bytes.length >= 13 && ["GIF87a", "GIF89a"].includes(String.fromCharCode(...bytes.subarray(0, 6)))) {
    mime = "image/gif";
    width = view.getUint16(6, true);
    height = view.getUint16(8, true);
  } else throw new PptxImportError("unsupported-media", "Supported image headers are PNG, JPEG and GIF.");
  if (!width || !height || width > 100000 || height > 100000 || width * height > 100000000)
    throw new PptxImportError("invalid-media", "The image dimensions are invalid or exceed 100 million pixels.");
  return { mimeType: mime, pixelWidth: width, pixelHeight: height };
}

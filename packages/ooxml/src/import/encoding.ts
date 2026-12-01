import { strFromU8 } from "fflate";
import { PptxImportError } from "./diagnostics.ts";

export function utf8(bytes: Uint8Array, part: string): string {
  for (let i = 0; i < bytes.length; ) {
    const first = bytes[i++]!;
    if (first < 0x80) continue;
    const count = first >= 0xc2 && first <= 0xdf ? 1 : first >= 0xe0 && first <= 0xef ? 2 : first >= 0xf0 && first <= 0xf4 ? 3 : -1;
    if (count < 0 || i + count > bytes.length) throw new PptxImportError("invalid-encoding", "Invalid UTF-8 byte sequence.", part);
    const second = bytes[i]!;
    if (
      (first === 0xe0 && second < 0xa0) ||
      (first === 0xed && second >= 0xa0) ||
      (first === 0xf0 && second < 0x90) ||
      (first === 0xf4 && second >= 0x90)
    )
      throw new PptxImportError("invalid-encoding", "UTF-8 character out of range.", part);
    for (let j = 0; j < count; j++)
      if ((bytes[i++]! & 0xc0) !== 0x80) throw new PptxImportError("invalid-encoding", "Invalid UTF-8 continuation byte.", part);
  }
  return strFromU8(bytes);
}

export function xmlText(bytes: Uint8Array, part: string): string {
  let text: string;
  let encoding = "utf-8";
  const little = (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0x3c && bytes[1] === 0);
  const big = (bytes[0] === 0xfe && bytes[1] === 0xff) || (bytes[0] === 0 && bytes[1] === 0x3c);
  if (little || big) {
    if (bytes.length % 2) throw new PptxImportError("invalid-encoding", "Invalid UTF-16 byte count.", part);
    encoding = little ? "utf-16le" : "utf-16be";
    const chunks: string[] = [];
    const start = bytes[0] === 0xff || bytes[0] === 0xfe ? 2 : 0;
    for (let i = start; i < bytes.length; i += 8192) {
      const chars: number[] = [];
      for (let j = i; j < Math.min(i + 8192, bytes.length); j += 2)
        chars.push(little ? bytes[j]! | (bytes[j + 1]! << 8) : (bytes[j]! << 8) | bytes[j + 1]!);
      chunks.push(String.fromCharCode(...chars));
    }
    text = chunks.join("");
  } else text = utf8(bytes, part).replace(/^\uFEFF/, "");
  const declaration = /^<\?xml\s[^?]*\bencoding\s*=\s*(['"])([^'"]+)\1/i.exec(text)?.[2]?.toLowerCase();
  if (declaration && declaration !== encoding && !(declaration === "utf-16" && (little || big)))
    throw new PptxImportError("unsupported-encoding", `Unsupported XML encoding: ${declaration}`, part);
  return text;
}

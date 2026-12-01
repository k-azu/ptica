import { PptxImportError } from "./diagnostics.ts";

export const partKey = (path: string) => path.replace(/[A-Z]/g, (letter) => letter.toLowerCase());

function segment(value: string): string {
  let decoded: string;
  try {
    decoded = decodeURIComponent(value);
  } catch {
    throw new PptxImportError("invalid-part-path", "Invalid escape in a part path.", value);
  }
  // biome-ignore lint/suspicious/noControlCharactersInRegex: 部品名に含まれる不正な制御文字を拒否するため。
  if (!decoded || /[\\/\x00-\x1f\x7f:?#]/.test(decoded) || decoded === "." || decoded === "..")
    throw new PptxImportError("invalid-part-path", "Invalid separator or name in a part path.", value);
  return decoded;
}

/** ZIP名とPartNameのURIエスケープは境界で一度だけ解決する。 */
export function partName(raw: string): string {
  if (raw.startsWith("/") || raw.endsWith("/"))
    throw new PptxImportError("invalid-part-path", "Specify part names as relative paths.", raw);
  return raw.split("/").map(segment).join("/");
}

export function targetPart(source: string, target: string): string {
  // biome-ignore lint/suspicious/noControlCharactersInRegex: 参照URIに含まれる不正な制御文字を拒否するため。
  if (!target || target.startsWith("//") || /[\\?#\x00-\x1f\x7f]/.test(target))
    throw new PptxImportError("invalid-relationship", "Invalid internal relationship path.", source);
  const result = target.startsWith("/") ? [] : source.split("/").slice(0, -1);
  for (const value of (target.startsWith("/") ? target.slice(1) : target).split("/")) {
    if (value === ".") continue;
    if (value === "..") {
      if (!result.length) throw new PptxImportError("invalid-relationship", "An internal relationship points outside the package.", source);
      result.pop();
    } else result.push(segment(value));
  }
  if (!result.length) throw new PptxImportError("invalid-relationship", "An internal relationship has no part name.", source);
  return result.join("/");
}

export function relationshipsPart(source: string): string {
  const at = source.lastIndexOf("/");
  return `${source.slice(0, at + 1)}_rels/${source.slice(at + 1)}.rels`;
}

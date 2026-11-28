import { type Color, VALUELESS_COLOR_TRANSFORMS } from "@ptica/core/engine";

// PowerPointはスライド上では dk1/lt1 ではなく、clrMap を経由する tx1/bg1 を使う。
const SCHEME_ALIAS: Partial<Record<string, string>> = { dk1: "tx1", lt1: "bg1", dk2: "tx2", lt2: "bg2" };

export function colorXml(c: Color, aliases = true): string {
  const alpha = c.alpha !== undefined && c.alpha !== 100000 ? `<a:alpha val="${c.alpha}"/>` : "";
  const transforms = (c.transforms ?? [])
    .map((t) => (VALUELESS_COLOR_TRANSFORMS.has(t.kind) ? `<a:${t.kind}/>` : `<a:${t.kind} val="${t.value}"/>`))
    .join("");
  return c.kind === "rgb"
    ? `<a:srgbClr val="${c.value}">${transforms}${alpha}</a:srgbClr>`
    : `<a:schemeClr val="${aliases ? (SCHEME_ALIAS[c.value] ?? c.value) : c.value}">${transforms}${alpha}</a:schemeClr>`;
}

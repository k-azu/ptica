import { type Color, VALUELESS_COLOR_TRANSFORMS } from "@ptica/core/engine";
import { COLOR_MAP } from "./enums.ts";

export function colorXml(c: Color, aliases = true): string {
  const alpha = c.alpha !== undefined && c.alpha !== 100000 ? `<a:alpha val="${c.alpha}"/>` : "";
  const transforms = (c.transforms ?? [])
    .map((t) => (VALUELESS_COLOR_TRANSFORMS.has(t.kind) ? `<a:${t.kind}/>` : `<a:${t.kind} val="${t.value}"/>`))
    .join("");
  return c.kind === "rgb"
    ? `<a:srgbClr val="${c.value}">${transforms}${alpha}</a:srgbClr>`
    : `<a:schemeClr val="${aliases ? COLOR_MAP.xml(c.value) : c.value}">${transforms}${alpha}</a:schemeClr>`;
}

import { PptxImportError } from "./diagnostics.ts";
import { elements, NS, type XmlNode } from "./xml.ts";

export const child = (node: XmlNode | undefined, namespace: string, name: string): XmlNode | undefined =>
  node?.children.find((c): c is XmlNode => typeof c !== "string" && c.namespace === namespace && c.name === name);
export const a = (node: XmlNode | undefined, name: string) => child(node, NS.drawing, name);
export const p = (node: XmlNode | undefined, name: string) => child(node, NS.presentation, name);
export const nodes = (node: XmlNode | undefined) => (node ? elements(node) : []);
export const textOf = (node: XmlNode | undefined): string =>
  node?.children.map((c) => (typeof c === "string" ? c : textOf(c))).join("") ?? "";
/** The value of an OOXML integer, or undefined when the text is not one, such as "1e5" or "0x10". */
export function integerOf(value: string | undefined): number | undefined {
  return value !== undefined && /^[+-]?\d+$/.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : undefined;
}
export function number(value: string | undefined, fallback: number, part: string): number {
  if (value === undefined) return fallback;
  const result = integerOf(value);
  if (result === undefined) throw new PptxImportError("invalid-value", "Invalid OOXML integer.", part);
  return result;
}
export function percentage(value: string | undefined, part: string): number {
  if (value !== undefined && /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)%$/.test(value)) {
    const result = Number(value.slice(0, -1)) / 100;
    if (!Number.isFinite(result)) throw new PptxImportError("invalid-value", "Invalid OOXML percentage.", part);
    return result;
  }
  return number(value, 100000, part) / 100000;
}

export function bool(value: string | undefined, fallback = false): boolean {
  return value === undefined ? fallback : value === "true" || value === "1";
}
export function placeholder(node: XmlNode): XmlNode | undefined {
  const nv = nodes(node).find((n) => n.namespace === NS.presentation && n.name.startsWith("nv"));
  return p(p(nv, "nvPr"), "ph");
}
export const shapeTree = (root: XmlNode | undefined) => p(p(root, "cSld"), "spTree");

/** The first `max` code points of the text, as schema length limits count them, so a surrogate pair stays whole. */
export function codePoints(text: string | undefined, max: number): string {
  return text === undefined ? "" : Array.from(text).slice(0, max).join("");
}

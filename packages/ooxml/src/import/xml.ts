import { EMU_PER_INCH, EMU_PER_POINT } from "@ptica/drawingml";
import { SaxesParser } from "saxes";
import { type ImportDiagnostics, type ImportSource, PptxImportError } from "./diagnostics.ts";
import { xmlText } from "./encoding.ts";
import type { ImportLimits } from "./limits.ts";

export const NS = {
  presentation: "http://schemas.openxmlformats.org/presentationml/2006/main",
  drawing: "http://schemas.openxmlformats.org/drawingml/2006/main",
  relationships: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  packageRelationships: "http://schemas.openxmlformats.org/package/2006/relationships",
  contentTypes: "http://schemas.openxmlformats.org/package/2006/content-types",
  compatibility: "http://schemas.openxmlformats.org/markup-compatibility/2006",
} as const;

const STRICT = "http://purl.oclc.org/ooxml/";

/**
 * Strict形式の名前空間・関係の種類を、Transitionalの同じ意味の名前へ読み替える。
 * 例: http://purl.oclc.org/ooxml/drawingml/main → http://schemas.openxmlformats.org/drawingml/2006/main
 * 該当しなければ undefined。
 */
export function transitionalName(uri: string): string | undefined {
  if (!uri.startsWith(STRICT)) return undefined;
  const [kind, name, ...rest] = uri.slice(STRICT.length).split("/");
  if (!kind || !name) return undefined;
  return `http://schemas.openxmlformats.org/${kind}/2006/${[name, ...rest].join("/")}`;
}

// Each factor is an exact integer: 914400 / 25.4 is 36000 in floating point too.
const EMU_PER_UNIT: Record<string, number> = {
  mm: EMU_PER_INCH / 25.4,
  cm: EMU_PER_INCH / 2.54,
  in: EMU_PER_INCH,
  pt: EMU_PER_POINT,
  pc: EMU_PER_POINT * 12,
  pi: EMU_PER_POINT * 12,
};

/** Local attribute names that carry OOXML Strict measures or percentages (never free-text attributes like name/descr/typeface). */
const STRICT_MEASURE_ATTRIBUTES = new Set([
  "x",
  "y",
  "cx",
  "cy",
  "w",
  "h",
  "l",
  "t",
  "r",
  "b",
  "g",
  "val",
  "pos",
  "amt",
  "sz",
  "marL",
  "marR",
  "marT",
  "marB",
  "indent",
  "defTabSz",
  "spc",
  "kern",
  "baseline",
  "lIns",
  "tIns",
  "rIns",
  "bIns",
  "tx",
  "ty",
  "sx",
  "sy",
  "blurRad",
  "dist",
  "rad",
  "wR",
  "hR",
  "fontScale",
  "lnSpcReduction",
  "d",
  "sp",
  "ang",
  "rot",
  "hue",
  "sat",
  "lum",
]);

/**
 * Strict形式の属性値を、Transitionalの表し方へ読み替える。百分率の文字列（"50%"）は1/1000%の整数、
 * 単位つきの長さ（"1in"・"2.54cm"・"72pt"）はEMUの整数にする。それ以外はそのまま。
 */
export function transitionalValue(value: string): string {
  const percent = /^(-?\d+(?:\.\d+)?)%$/.exec(value);
  if (percent) return String(Math.round(Number(percent[1]) * 1000));
  const measure = /^(-?\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)$/.exec(value);
  if (measure) return String(Math.round(Number(measure[1]) * EMU_PER_UNIT[measure[2]!]!));
  return value;
}

export interface XmlNode {
  name: string;
  namespace: string;
  attributes: Record<string, string>;
  children: (XmlNode | string)[];
}

export const expandedName = (namespace: string, name: string) => `{${namespace}}${name}`;
export const elements = (node: XmlNode): XmlNode[] => node.children.filter((child): child is XmlNode => typeof child !== "string");
export const children = (node: XmlNode, namespace: string, name: string): XmlNode[] =>
  elements(node).filter((child) => child.namespace === namespace && child.name === name);
export function requiredAttribute(node: XmlNode, name: string, part: string): string {
  const value = node.attributes[name];
  if (!value) throw new PptxImportError("invalid-xml", `Missing required attribute: ${node.name}.${name}`, part);
  return value;
}

export interface XmlContext {
  limits: ImportLimits;
  diagnostics: ImportDiagnostics;
  /** Names the location of a diagnostic in part, such as the slide that a slide part holds. Without it, only the part. */
  sourceOf?: (part: string) => ImportSource;
  nodes: number;
  supportedNamespaces?: ReadonlySet<string>;
  /** 既知の狭い分岐だけを、分野別の読み取り処理で解決する。名前空間全体の対応とは扱わない。 */
  resolveAlternateContent?: (content: AlternateContent) => XmlNode[] | undefined;
  /** Strict形式の要素を読んだら true にする。 */
  strict?: boolean;
}

export interface AlternateContent {
  root: XmlNode;
  parent: XmlNode | undefined;
  node: XmlNode;
  choices: { node: XmlNode; requires: readonly string[] }[];
  fallback: XmlNode | undefined;
}

export function readXml(
  bytes: Uint8Array,
  part: string,
  context: XmlContext,
  onOpen?: (node: XmlNode, contentStart: number) => void,
): XmlNode {
  if (bytes.length > context.limits.xmlPartBytes) throw new PptxImportError("limit-exceeded", "The XML part size exceeds the limit.", part);
  const parser = new SaxesParser({ xmlns: true });
  const stack: XmlNode[] = [];
  const required = new WeakMap<XmlNode, string[]>();
  const mustUnderstand = new WeakMap<XmlNode, string[]>();
  const supported = context.supportedNamespaces ?? new Set<string>([NS.presentation, NS.drawing, NS.relationships]);
  let root: XmlNode | undefined;
  let compatibility = false;
  const count = () => {
    if (++context.nodes > context.limits.xmlNodes)
      throw new PptxImportError("limit-exceeded", "The total number of XML nodes exceeds the limit.", part);
  };
  const namespaces = (value: string) => {
    if (!value.trim()) throw new PptxImportError("invalid-compatibility", "The list of compatibility namespaces is empty.", part);
    return value
      .trim()
      .split(/\s+/)
      .map((prefix) => {
        const uri = parser.resolve(prefix);
        if (!uri) throw new PptxImportError("invalid-compatibility", `Undeclared compatibility namespace: ${prefix}`, part);
        return transitionalName(uri) ?? uri;
      });
  };
  parser.on("doctype", () => {
    throw new PptxImportError("unsupported-xml", "DTDs and external entity declarations are not supported.", part);
  });
  parser.on("opentag", (tag) => {
    count();
    if (stack.length >= context.limits.xmlDepth) throw new PptxImportError("limit-exceeded", "The XML depth exceeds the limit.", part);
    const attributes: Record<string, string> = Object.create(null);
    // Strict形式は、名前空間と値の表し方をTransitionalへ読み替えて、以降の処理を共通にする。
    const strictNamespace = transitionalName(tag.uri);
    if (strictNamespace) context.strict = true;
    for (const attribute of Object.values(tag.attributes)) {
      if (attribute.uri === "http://www.w3.org/2000/xmlns/") continue;
      const uri = attribute.uri ? (transitionalName(attribute.uri) ?? attribute.uri) : "";
      const value =
        strictNamespace && !uri && STRICT_MEASURE_ATTRIBUTES.has(attribute.local) ? transitionalValue(attribute.value) : attribute.value;
      attributes[uri ? expandedName(uri, attribute.local) : attribute.local] = value;
    }
    const node: XmlNode = { name: tag.local, namespace: strictNamespace ?? tag.uri, attributes, children: [] };
    if (node.namespace === NS.compatibility) compatibility = true;
    if (node.namespace === NS.compatibility && node.name === "Choice")
      required.set(node, namespaces(requiredAttribute(node, "Requires", part)));
    const must = attributes[expandedName(NS.compatibility, "MustUnderstand")];
    if (must !== undefined) {
      compatibility = true;
      mustUnderstand.set(node, namespaces(must));
    }
    if (stack.length) stack.at(-1)!.children.push(node);
    else root = node;
    if (!tag.isSelfClosing) onOpen?.(node, parser.position);
    stack.push(node);
  });
  parser.on("closetag", () => {
    stack.pop();
  });
  const text = (value: string) => {
    if (stack.length && value) {
      count();
      stack.at(-1)!.children.push(value);
    }
  };
  parser.on("text", text);
  parser.on("cdata", text);
  try {
    parser.write(xmlText(bytes, part)).close();
  } catch (error) {
    if (error instanceof PptxImportError) throw error;
    throw new PptxImportError("invalid-xml", `Failed to read the XML: ${String(error)}`, part);
  }
  if (!root) throw new PptxImportError("invalid-xml", "The XML has no root element.", part);
  if (!compatibility) return root;
  function visit(node: XmlNode, parent?: XmlNode): (XmlNode | string)[] {
    if (mustUnderstand.get(node)?.some((uri) => !supported.has(uri)))
      throw new PptxImportError("unsupported-xml", "A required XML extension is not supported.", part);
    if (node.namespace === NS.compatibility && node.name === "AlternateContent") {
      const branches = elements(node);
      let fallback: XmlNode | undefined;
      let selected: XmlNode | undefined;
      let choices = 0;
      if (node.children.some((child) => typeof child === "string" && child.trim()))
        throw new PptxImportError("invalid-compatibility", "A compatibility branch contains text directly.", part);
      for (const branch of branches) {
        if (branch.namespace !== NS.compatibility)
          throw new PptxImportError("invalid-compatibility", "Invalid child element in a compatibility branch.", part);
        if (branch.name === "Choice" && !fallback) {
          choices++;
          if (!selected && required.get(branch)!.every((uri) => supported.has(uri))) selected = branch;
        } else if (branch.name === "Fallback" && !fallback) fallback = branch;
        else throw new PptxImportError("invalid-compatibility", "Invalid order or number of compatibility branches.", part);
      }
      if (!choices) throw new PptxImportError("invalid-compatibility", "The compatibility branch has no Choice.", part);
      const resolved = context.resolveAlternateContent?.({
        root: root!,
        parent,
        node,
        choices: branches.filter((b) => b.name === "Choice").map((b) => ({ node: b, requires: required.get(b)! })),
        fallback,
      });
      if (resolved) return resolved.flatMap((child) => visit(child, node));
      selected ??= fallback;
      if (!selected) {
        context.diagnostics.add(
          "unsupported-alternate-content",
          "No supported compatibility branch or fallback content.",
          context.sourceOf?.(part) ?? { part },
          "missing",
        );
        return [];
      }
      if (selected === fallback)
        context.diagnostics.add(
          "unsupported-alternate-content",
          "Used the fallback content of an XML extension.",
          context.sourceOf?.(part) ?? { part },
          "approximated",
        );
      if (mustUnderstand.get(selected)?.some((uri) => !supported.has(uri)))
        throw new PptxImportError("unsupported-xml", "The selected compatibility branch requires an unsupported extension.", part);
      return selected.children.flatMap((child) => (typeof child === "string" ? [child] : visit(child, selected)));
    }
    if (node.namespace === NS.compatibility && (node.name === "Choice" || node.name === "Fallback"))
      throw new PptxImportError("invalid-compatibility", "A compatibility branch is outside AlternateContent.", part);
    node.children = node.children.flatMap((child) => (typeof child === "string" ? [child] : visit(child, node)));
    return [node];
  }
  const normalized = visit(root);
  if (normalized.length !== 1 || typeof normalized[0] === "string")
    throw new PptxImportError("invalid-xml", "Invalid XML root element.", part);
  return normalized[0]!;
}

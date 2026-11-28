import { XMLParser } from "fast-xml-parser";
import { SaxesParser } from "saxes";

export const NS = {
  presentation: "http://schemas.openxmlformats.org/presentationml/2006/main",
  drawing: "http://schemas.openxmlformats.org/drawingml/2006/main",
  properties: "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
  relationships: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};

export interface XmlNode {
  name: string;
  namespace: string;
  attributes: Record<string, string>;
  children: (XmlNode | string)[];
}

const options = {
  ignoreAttributes: false,
  attributeNamePrefix: "",
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: false,
  removeNSPrefix: false,
  ignoreDeclaration: true,
  ignorePiTags: true,
  maxNestedTags: 64,
  processEntities: false,
  cdataPropName: "#cdata",
  jPath: false,
};
const ordered = new XMLParser({ ...options, preserveOrder: true });
const compact = new XMLParser({ ...options, preserveOrder: false });

function checkDeclaration(xml: string): void {
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error("DTD・実体宣言は評価対象外です");
}

/** 比較専用。異なる種類の兄弟要素の順序が失われるため、インポートには採用しない。 */
export function parseCompact(xml: string): unknown {
  checkDeclaration(xml);
  return compact.parse(xml, true);
}

type RawNode = Record<string, RawNode[] | Record<string, string> | string>;

// 5.11.2の既定設定は数値文字参照を復号しない。CDATAと区別し、一度だけ復号する。
function decode(value: string): string {
  const entities: Record<string, string> = { amp: "&", lt: "<", gt: ">", apos: "'", quot: '"' };
  return value.replace(/&([^;]*);/g, (_, entity: string) => {
    if (Object.hasOwn(entities, entity)) return entities[entity]!;
    if (!/^#(?:[0-9]+|x[0-9a-fA-F]+)$/.test(entity)) throw new Error(`未対応の文字参照です: &${entity};`);
    const code = entity.startsWith("#x") ? Number.parseInt(entity.slice(2), 16) : Number(entity.slice(1));
    if (
      ![9, 10, 13].includes(code) &&
      !(code >= 0x20 && code <= 0xd7ff) &&
      !(code >= 0xe000 && code <= 0xfffd) &&
      !(code >= 0x10000 && code <= 0x10ffff)
    )
      throw new Error("XMLで使えない文字参照です");
    return String.fromCodePoint(code);
  });
}

export function parseXml(xml: string): XmlNode {
  checkDeclaration(xml);
  const raw = ordered.parse(xml, true) as RawNode[];
  function resolve(name: string, scope: Record<string, string>, attribute = false): [string, string] {
    const colon = name.indexOf(":");
    if (colon < 0) return [attribute ? "" : (scope[""] ?? ""), name];
    const prefix = name.slice(0, colon);
    if (!Object.hasOwn(scope, prefix)) throw new Error(`未宣言の名前空間接頭辞です: ${prefix}`);
    return [scope[prefix]!, name.slice(colon + 1)];
  }
  function convert(nodes: RawNode[], inherited: Record<string, string>, depth: number): (XmlNode | string)[] {
    if (depth > 64) throw new Error("XMLの深さが上限を超えています");
    return nodes.map((rawNode) => {
      if ("#text" in rawNode) return decode(String(rawNode["#text"]));
      if ("#cdata" in rawNode) return (rawNode["#cdata"] as RawNode[]).map((node) => node["#text"]).join("");
      const name = Object.keys(rawNode).find((key) => key !== ":@")!;
      const attrs = (rawNode[":@"] ?? {}) as Record<string, string>;
      const scope = { ...inherited };
      for (const [key, value] of Object.entries(attrs)) {
        if (key === "xmlns") scope[""] = decode(value);
        else if (key.startsWith("xmlns:")) scope[key.slice(6)] = decode(value);
      }
      const attributes: Record<string, string> = Object.create(null);
      for (const [key, value] of Object.entries(attrs)) {
        if (key === "xmlns" || key.startsWith("xmlns:")) continue;
        const [uri, local] = resolve(key, scope, true);
        const expanded = uri ? `{${uri}}${local}` : local;
        if (Object.hasOwn(attributes, expanded)) throw new Error(`属性が重複しています: ${expanded}`);
        attributes[expanded] = decode(value);
      }
      const [namespace, local] = resolve(name, scope);
      return { name: local, namespace, attributes, children: convert(rawNode[name] as RawNode[], scope, depth + 1) };
    });
  }
  const nodes = convert(raw, { xml: "http://www.w3.org/XML/1998/namespace" }, 0);
  const roots = nodes.filter((node): node is XmlNode => typeof node !== "string");
  if (roots.length !== 1) throw new Error("XMLのルート要素は1つ必要です");
  return roots[0]!;
}

export function* walk(node: XmlNode): Generator<XmlNode> {
  yield node;
  for (const child of node.children) if (typeof child !== "string") yield* walk(child);
}

export function textOf(node: XmlNode): string {
  return node.children.map((child) => (typeof child === "string" ? child : textOf(child))).join("");
}

export function parseSaxes(xml: string): XmlNode {
  const parser = new SaxesParser({ xmlns: true });
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  parser.on("doctype", () => {
    throw new Error("DTD・実体宣言は評価対象外です");
  });
  parser.on("opentag", (tag) => {
    if (stack.length >= 64) throw new Error("XMLの深さが上限を超えています");
    const attributes: Record<string, string> = Object.create(null);
    for (const attribute of Object.values(tag.attributes)) {
      if (attribute.uri === "http://www.w3.org/2000/xmlns/") continue;
      attributes[attribute.uri ? `{${attribute.uri}}${attribute.local}` : attribute.local] = attribute.value;
    }
    const node: XmlNode = { name: tag.local, namespace: tag.uri, attributes, children: [] };
    if (stack.length) stack.at(-1)!.children.push(node);
    else root = node;
    stack.push(node);
  });
  parser.on("closetag", () => {
    stack.pop();
  });
  const text = (value: string) => {
    if (stack.length) stack.at(-1)!.children.push(value);
  };
  parser.on("text", text);
  parser.on("cdata", text);
  parser.write(xml).close();
  if (!root) throw new Error("XMLのルート要素がありません");
  return root;
}

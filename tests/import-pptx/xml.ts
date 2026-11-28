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

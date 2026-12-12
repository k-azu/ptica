import { child, nodes } from "./helpers.ts";
import type { PptxPackage } from "./index.ts";
import { DEFAULT_IMPORT_LABELS } from "./labels.ts";
import { expandedName, NS, type XmlNode } from "./xml.ts";

export const DIAGRAM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
export const DIAGRAM_DRAWING_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const DRAWING_REL = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";
export const DRAWING_TYPE = "application/vnd.ms-office.drawingml.diagramDrawing+xml";

/** 図ごとのdataModelExtをたどる。スライド上の最初のdiagramDrawingを選ぶと別のSmartArtを取り込んでしまう。 */
export function smartArtDrawing(pkg: PptxPackage, owner: string, data: XmlNode): { part: string; tree: XmlNode } | undefined {
  const ids = child(data, DIAGRAM_NS, "relIds");
  const modelRel = pkg.relationships(owner).get(ids?.attributes[expandedName(NS.relationships, "dm")] ?? "");
  if (!modelRel || modelRel.external || modelRel.type !== `${NS.relationships}/diagramData` || !pkg.archive.has(modelRel.target)) return;
  const model = pkg.xml(modelRel.target);
  if (model.namespace !== DIAGRAM_NS || model.name !== "dataModel") return;
  const extensions = child(model, DIAGRAM_NS, "extLst");
  const ext = nodes(extensions)
    .flatMap(nodes)
    .find((n) => n.namespace === DIAGRAM_DRAWING_NS && n.name === "dataModelExt");
  const id = ext?.attributes.relId;
  if (!id) return;
  // 保存元により、relIdはデータ部品または所有スライドの関係に置かれる。明示されたIDだけを解決する。
  const rel = [pkg.relationships(modelRel.target).get(id), pkg.relationships(owner).get(id)].find((rel) => rel?.type === DRAWING_REL);
  if (!rel || rel.external || rel.type !== DRAWING_REL || !pkg.archive.has(rel.target) || pkg.contentType(rel.target) !== DRAWING_TYPE)
    return;
  const drawing = pkg.xml(rel.target);
  if (drawing.namespace !== DIAGRAM_DRAWING_NS || drawing.name !== "drawing") return;
  const tree = child(drawing, DIAGRAM_DRAWING_NS, "spTree");
  if (!tree) return;
  return { part: rel.target, tree: normalize(tree) };
}

function normalize(node: XmlNode): XmlNode {
  return {
    ...node,
    namespace: node.namespace === DIAGRAM_DRAWING_NS ? NS.presentation : node.namespace,
    attributes: { ...node.attributes },
    children: node.children.map((n) => (typeof n === "string" ? n : normalize(n))),
  };
}

/** 保存された文字矩形を独立した編集可能な図形にする。省略した余白をtxXfrmへ追加せず、明示した余白は保持する。 */
/** textName names the text boxes made from the text of SmartArt shapes. */
export function smartArtShapes(tree: XmlNode, textName = DEFAULT_IMPORT_LABELS.smartArtText): XmlNode[] {
  return nodes(tree).flatMap((shape) => {
    if (shape.name === "grpSp") return [{ ...shape, children: smartArtShapes(shape, textName) }];
    const body = child(shape, NS.presentation, "txBody");
    const textTransform = child(shape, NS.presentation, "txXfrm");
    if (shape.name !== "sp" || !body || !textTransform) return [shape];
    const node = (name: string, namespace: string, children: XmlNode[] = [], attributes: Record<string, string> = {}): XmlNode => ({
      name,
      namespace,
      children,
      attributes,
    });
    const text = {
      ...shape,
      attributes: { ...shape.attributes, pticaSmartArtText: "1" },
      children: [
        node("nvSpPr", NS.presentation, [
          node("cNvPr", NS.presentation, [], { name: textName }),
          node("cNvSpPr", NS.presentation, [], { txBox: "1" }),
        ]),
        node("spPr", NS.presentation, [
          { ...textTransform, name: "xfrm", namespace: NS.drawing },
          node("noFill", NS.drawing),
          node("ln", NS.drawing, [node("noFill", NS.drawing)]),
        ]),
        ...nodes(shape).filter((n) => n.name === "style"),
        {
          ...body,
          children: body.children.map((n) =>
            typeof n !== "string" && n.name === "bodyPr"
              ? {
                  ...n,
                  attributes: {
                    ...n.attributes,
                    lIns: n.attributes.lIns ?? "0",
                    tIns: n.attributes.tIns ?? "0",
                    rIns: n.attributes.rIns ?? "0",
                    bIns: n.attributes.bIns ?? "0",
                  },
                }
              : n,
          ),
        },
      ],
    };
    return [{ ...shape, children: shape.children.filter((n) => typeof n === "string" || !["txBody", "txXfrm"].includes(n.name)) }, text];
  });
}

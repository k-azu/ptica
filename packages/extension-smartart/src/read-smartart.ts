import { type SmartArtCompositeLayout, type SmartArtXml, VENN_LAYOUT_ID } from "@ptica/drawingml/diagram";
import type { PptxDiagramBindingContext, PptxDiagramBindingReader } from "@ptica/ooxml";
import { child, DIAGRAM_NS, expandedName, xmlNamespaces as NS, nodes, type XmlNode } from "@ptica/ooxml/adapter";
import { bindSmartArt, SMART_ART_ID, type SmartArt } from "./binding.ts";

const dgm = (node: XmlNode | undefined, name: string) => node && child(node, DIAGRAM_NS, name);

/** パーサー内部の辞書を、通常のJSONと同じプロトタイプの永続データへ変換する。 */
export function smartArtSourceXml(node: XmlNode): SmartArtXml {
  return {
    name: node.name,
    namespace: node.namespace,
    attributes: { ...node.attributes },
    children: node.children.map((c) => (typeof c === "string" ? c : smartArtSourceXml(c))),
  };
}

/** countによるchooseだけを評価する。未知の条件を勝手にelseへ流さない。 */
function countChildren(node: XmlNode, count: number): XmlNode[] | undefined {
  const result: XmlNode[] = [];
  for (const item of nodes(node)) {
    if (item.name !== "choose") {
      result.push(item);
      continue;
    }
    let chosen: XmlNode | undefined;
    for (const branch of nodes(item)) {
      if (branch.name === "else") {
        chosen ??= branch;
        break;
      }
      const attrs = branch.attributes,
        value = Number(attrs.val);
      if (branch.name !== "if" || attrs.func !== "cnt" || !Number.isFinite(value)) return;
      if (!((attrs.axis === "ch" && attrs.ptType === "node") || (attrs.axis === "root ch" && attrs.ptType === "all node"))) return;
      const match =
        attrs.op === "equ"
          ? count === value
          : attrs.op === "neq"
            ? count !== value
            : attrs.op === "gt"
              ? count > value
              : attrs.op === "gte"
                ? count >= value
                : attrs.op === "lt"
                  ? count < value
                  : attrs.op === "lte"
                    ? count <= value
                    : undefined;
      if (match === undefined) return;
      if (match) {
        chosen = branch;
        break;
      }
    }
    if (chosen) {
      const selected = countChildren(chosen, count);
      if (!selected) return;
      result.push(...selected);
    }
  }
  return result;
}

/** venn1のcomposite制約を読み、項目数ごとの配置を宣言のままCoreへ渡す。 */
export function readSmartArtCompositeLayout(root: XmlNode): SmartArtCompositeLayout | undefined {
  // PowerPointは同名の配置定義を保存すると#1などの枝番を付ける。照合時だけ除き、原本のIDは保持する。
  const layoutId = (root.attributes.uniqueId ?? "").replace(/#[0-9]+$/, "");
  if (!["urn:microsoft.com/office/officeart/2005/8/layout/venn1", VENN_LAYOUT_ID].includes(layoutId)) return;
  const layoutNode = dgm(root, "layoutNode");
  const maxChildren = Number(dgm(dgm(layoutNode, "varLst"), "chMax")?.attributes.val);
  if (!layoutNode || !Number.isInteger(maxChildren) || maxChildren < 1 || maxChildren > 100) return;
  const variants: SmartArtCompositeLayout["variants"] = [];
  for (let count = 1; count <= maxChildren; count++) {
    const selected = countChildren(layoutNode, count);
    if (!selected) return;
    const alg = selected.find((n) => n.name === "alg");
    const aspect = Number(nodes(alg).find((n) => n.name === "param" && n.attributes.type === "ar")?.attributes.val);
    if (alg?.attributes.type !== "composite" || !Number.isFinite(aspect) || aspect <= 0) return;
    // Coreのcompositeは既定の中央配置を扱う。別の配置を中央へ置き換えず、保存済み図形へ変換する。
    if (
      nodes(alg).some(
        (n) =>
          n.name === "param" &&
          ((n.attributes.type === "horzAlign" && n.attributes.val !== "ctr") ||
            (n.attributes.type === "vertAlign" && n.attributes.val !== "mid")),
      )
    )
      return;
    const constraints: SmartArtCompositeLayout["variants"][number]["constraints"] = [];
    for (const constraint of selected.filter((n) => n.name === "constrLst").flatMap(nodes)) {
      const a = constraint.attributes;
      if (a.type === "primFontSz") continue;
      if (
        !["l", "t", "r", "b", "ctrX", "ctrY", "w", "h"].includes(a.type ?? "") ||
        a.for !== "ch" ||
        !a.forName ||
        (a.op && a.op !== "equ")
      )
        return;
      if (a.refFor || a.refForName || (a.refType && !["w", "h"].includes(a.refType))) return;
      const factor = Number(a.fact ?? (a.refType ? 1 : 0)),
        value = a.val === undefined ? undefined : Number(a.val);
      if (!Number.isFinite(factor) || (value !== undefined && !Number.isFinite(value))) return;
      constraints.push({
        target: a.forName,
        type: a.type as (typeof constraints)[number]["type"],
        reference: a.refType === "h" ? "h" : "w",
        factor,
        ...(value !== undefined ? { value } : {}),
      });
    }
    const slots: SmartArtCompositeLayout["variants"][number]["slots"] = [];
    for (const item of selected.filter((n) => n.name === "forEach")) {
      const index = Number(item.attributes.st ?? 1);
      if (index > count) continue;
      if (item.attributes.axis !== "ch" || item.attributes.ptType !== "node" || item.attributes.cnt !== "1") return;
      const selectedNodes = countChildren(item, count)?.filter((n) => n.name === "layoutNode");
      const shape = selectedNodes?.find((n) => dgm(n, "shape")?.attributes.hideGeom !== "1");
      const text = selectedNodes?.find((n) => dgm(n, "alg")?.attributes.type === "tx");
      if (!shape?.attributes.name || !text?.attributes.name) return;
      slots[index - 1] = { shape: shape.attributes.name, text: text.attributes.name };
    }
    if (slots.length !== count || Array.from({ length: count }, (_, i) => !slots[i]).some(Boolean)) return;
    variants.push({ count, aspect, constraints, slots });
  }
  return { maxChildren, variants };
}

/** 対応するレイアウトと、保存済みの表示ノードを結ぶ。階層・未知のレイアウトは通常図形への変換を継続する。 */
export function readNativeSmartArt(data: XmlNode, context: PptxDiagramBindingContext): SmartArt | undefined {
  const bindings = context.modelNodes;
  const ids = dgm(data, "relIds");
  const sourcePart = (key: string, type: string, name: string) => {
    const content = type === "diagramQuickStyle" ? "diagramStyle" : type;
    const xml = context
      .related(
        ids?.attributes[expandedName(NS.relationships, key)] ?? "",
        `${NS.relationships}/${type}`,
        `application/vnd.openxmlformats-officedocument.drawingml.${content}+xml`,
      )
      ?.xml();
    return xml?.namespace === DIAGRAM_NS && xml.name === name ? xml : undefined;
  };
  const model = sourcePart("dm", "diagramData", "dataModel"),
    definition = sourcePart("lo", "diagramLayout", "layoutDef");
  const colors = sourcePart("cs", "diagramColors", "colorsDef"),
    style = sourcePart("qs", "diagramQuickStyle", "styleDef");
  if (!model || !definition || !colors || !style) return;
  // 接頭辞を値として持つ互換属性は、元の名前空間スコープの保存が必要。解釈せず書き戻さない。
  const scopedNames = (node: XmlNode): boolean =>
    Object.keys(node.attributes).some((key) => key.startsWith(`{${NS.compatibility}}`)) || nodes(node).some(scopedNames);
  if ([model, definition, colors, style].some(scopedNames)) return;
  const layout = readSmartArtCompositeLayout(definition);
  if (!layout) return;
  const points = nodes(dgm(model, "ptLst"));
  const occupied = new Set([...points, ...nodes(dgm(model, "cxnLst"))].map((n) => n.attributes.modelId));
  let nextModelId = 0;
  const root = points.find((point) => point.attributes.type === "doc");
  const nodesOnly = points.filter((point) => !point.attributes.type || point.attributes.type === "node");
  const edges = nodes(dgm(model, "cxnLst")).filter((edge) => !edge.attributes.type || edge.attributes.type === "parOf");
  if (
    !root?.attributes.modelId ||
    edges.length !== nodesOnly.length ||
    edges.some((edge) => edge.attributes.srcId !== root.attributes.modelId)
  )
    return;
  const ordered = edges.toSorted((a, b) => Number(a.attributes.srcOrd ?? 0) - Number(b.attributes.srcOrd ?? 0));
  const variant = layout.variants.find((v) => v.count === ordered.length);
  if (!variant) return;
  const diagramNodes: SmartArt["nodes"] = [];
  for (const [i, edge] of ordered.entries()) {
    const point = nodesOnly.find((point) => point.attributes.modelId === edge.attributes.destId);
    if (!point) return;
    const presentations = points.filter(
      (p) => p.attributes.type === "pres" && dgm(p, "prSet")?.attributes.presAssocID === point.attributes.modelId,
    );
    const shape = presentations.find((p) => dgm(p, "prSet")?.attributes.presName === variant.slots[i]!.shape);
    const text = presentations.find((p) => dgm(p, "prSet")?.attributes.presName === variant.slots[i]!.text);
    const ids = bindings.get(shape?.attributes.modelId ?? "");
    if (!ids?.shapeId || !ids.textId || !shape?.attributes.modelId || !text?.attributes.modelId) return;
    let textPresentationId = text.attributes.modelId;
    // 1項目のvenn1は図形と本文を1つの表示点にまとめる。増やしたときの本文用IDも別に予約する。
    if (textPresentationId === shape.attributes.modelId) {
      while (occupied.has(String(nextModelId))) nextModelId++;
      textPresentationId = String(nextModelId++);
      occupied.add(textPresentationId);
    }
    diagramNodes.push({
      modelId: point.attributes.modelId!,
      shapeId: ids.shapeId,
      textId: ids.textId,
      shapePresentationId: shape.attributes.modelId,
      textPresentationId,
    });
  }
  return {
    layoutId: definition.attributes.uniqueId!,
    rootModelId: root.attributes.modelId,
    nodes: diagramNodes,
    layout,
    source: {
      data: smartArtSourceXml(model),
      layout: smartArtSourceXml(definition),
      colors: smartArtSourceXml(colors),
      style: smartArtSourceXml(style),
    },
  };
}

export const diagramBindingReader: PptxDiagramBindingReader = {
  extension: SMART_ART_ID,
  dataVersion: 1,
  read(data, context) {
    const candidate = readNativeSmartArt(data, context);
    const bound = new Set(candidate?.nodes.flatMap((node) => [node.shapeId, node.textId]));
    // 未解釈の装飾をnative編集時に消さない。全ての子を対応付けられる場合だけ自動配置を有効にする。
    const smartArt =
      candidate &&
      bound.size === candidate.nodes.length * 2 &&
      bound.size === context.childIds.length &&
      context.childIds.every((id) => bound.has(id))
        ? candidate
        : undefined;
    return smartArt ? bindSmartArt(smartArt) : undefined;
  },
};

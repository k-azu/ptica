import type { GroupElement, ShapeElement } from "@ptica/core/engine";
import type { SmartArtXml } from "@ptica/drawingml/diagram";
import {
  attrs,
  DIAGRAM_NS,
  type DrawingXml,
  escapeAttr,
  escapeText,
  PML_NS,
  type PptxDiagramGroupWriter,
  XML_DECL,
} from "@ptica/ooxml/adapter";
import { readSmartArt, SMART_ART_ID } from "./binding.ts";

const DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const XML = "http://www.w3.org/XML/1998/namespace";
const elements = (node: SmartArtXml | undefined) => node?.children.filter((n): n is SmartArtXml => typeof n !== "string") ?? [];
const child = (node: SmartArtXml | undefined, name: string) => elements(node).find((n) => n.namespace === DGM && n.name === name);

/** 補助定義の名前空間を保つ。元の接頭辞に依存せず、決定的な名前で再構成する。 */
export function smartArtXml(node: SmartArtXml, childrenXml?: string): string {
  const namespaces = new Map([
    [DGM, "dgm"],
    [DSP, "dsp"],
    [A, "a"],
    [R, "r"],
    [XML, "xml"],
  ]);
  const attributeName = (key: string): [string, string] => {
    const match = /^\{([^}]+)\}(.+)$/.exec(key);
    return match ? [match[1]!, match[2]!] : ["", key];
  };
  const add = (uri: string) => {
    if (uri && !namespaces.has(uri)) namespaces.set(uri, `ns${namespaces.size}`);
  };
  const visit = (n: SmartArtXml) => {
    add(n.namespace);
    for (const key of Object.keys(n.attributes)) add(attributeName(key)[0]);
    for (const c of elements(n)) visit(c);
  };
  visit(node);
  const name = (uri: string, local: string) => {
    if (!/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(local)) throw new Error("Invalid SmartArt XML name.");
    return uri ? `${namespaces.get(uri)}:${local}` : local;
  };
  const write = (n: SmartArtXml, root = false): string => {
    const tag = name(n.namespace, n.name);
    const ns = root
      ? [...namespaces]
          .filter(([uri]) => uri !== XML)
          .map(([uri, prefix]) => ` xmlns:${prefix}="${escapeAttr(uri)}"`)
          .join("")
      : "";
    const attributes = Object.entries(n.attributes)
      .map(([key, value]) => {
        const [uri, local] = attributeName(key);
        return ` ${name(uri, local)}="${escapeAttr(value)}"`;
      })
      .join("");
    return `<${tag}${ns}${attributes}>${root && childrenXml !== undefined ? childrenXml : n.children.map((c) => (typeof c === "string" ? escapeText(c) : write(c))).join("")}</${tag}>`;
  };
  return write(node, true);
}

function modelExtension(node: SmartArtXml, relId: string): SmartArtXml {
  return {
    ...node,
    ...(node.namespace === DSP && node.name === "dataModelExt" ? { attributes: { ...node.attributes, relId } } : {}),
    children: node.children.map((c) => (typeof c === "string" ? c : modelExtension(c, relId))),
  };
}

/** 通常図形と本文から表示キャッシュを作り、データモデルにも現在の本文・書式を重ねる。 */
export function smartArtParts(
  group: GroupElement,
  ctx: DrawingXml,
  drawingRelId: string,
): { data: string; layout: string; colors: string; style: string; drawing: string } {
  const art = readSmartArt(group);
  if (!art) throw new Error("SmartArt data not found.");
  const variant = art.layout.variants.find((v) => v.count === art.nodes.length);
  if (!variant) throw new Error("No layout for this number of SmartArt items.");
  const sourcePoints = elements(child(art.source.data, "ptLst"));
  const sourceConnections = elements(child(art.source.data, "cxnLst"));
  const root = sourcePoints.find((p) => p.attributes.modelId === art.rootModelId);
  const sourceRootPres = sourcePoints.find((p) => child(p, "prSet")?.attributes.presAssocID === art.rootModelId);
  if (!root || !sourceRootPres?.attributes.modelId) throw new Error("SmartArt root data point not found.");
  const rootPresId = sourceRootPres.attributes.modelId;
  const template = sourcePoints.find((p) => !p.attributes.type || p.attributes.type === "node");
  if (!template) throw new Error("SmartArt data point template not found.");
  const pointXml = [smartArtXml(root), smartArtXml(sourceRootPres)],
    connections: string[] = [],
    drawings: string[] = [];
  const occupied = new Set([
    art.rootModelId,
    rootPresId,
    ...art.nodes.flatMap((n) => [n.modelId, n.shapePresentationId, n.textPresentationId]),
    ...sourceConnections.map((n) => n.attributes.modelId!),
  ]);
  let edgeId = 1000000000,
    presOrd = 0;
  const connect = (srcId: string, destId: string, type: string, srcOrd: number) => {
    const original = sourceConnections.find(
      (n) => n.attributes.srcId === srcId && n.attributes.destId === destId && (n.attributes.type ?? "parOf") === type,
    );
    while (occupied.has(String(edgeId))) edgeId++;
    const id = original?.attributes.modelId ?? String(edgeId++);
    occupied.add(id);
    connections.push(
      `<dgm:cxn${attrs({ ...original?.attributes, modelId: id, type, srcId, destId, srcOrd, destOrd: 0, ...(type !== "parOf" ? { presId: art.layoutId } : {}) })}/>`,
    );
    if (original && type === "parOf")
      for (const transition of sourcePoints.filter(
        (p) => p.attributes.cxnId === id && ["parTrans", "sibTrans"].includes(p.attributes.type ?? ""),
      ))
        pointXml.push(smartArtXml(transition));
  };
  for (const [i, node] of art.nodes.entries()) {
    const shape = group.children.find((el) => el.id === node.shapeId) as ShapeElement;
    const text = group.children.find((el) => el.id === node.textId) as ShapeElement;
    if (shape?.type !== "shape" || text?.type !== "shape" || !text.text) throw new Error("SmartArt shape or text not found.");
    const relative = { ...shape, frame: { ...shape.frame, x: shape.frame.x - group.frame.x, y: shape.frame.y - group.frame.y } };
    const xml = ctx.shape(relative, ["nodes", i]);
    const properties = /<p:spPr>([\s\S]*?)<\/p:spPr>/.exec(xml)?.[1];
    if (properties === undefined) throw new Error("Cannot export SmartArt shape formatting.");
    const body = ctx.text(text.text, ["nodes", i, "text"]);
    const textXml = body.replace(/^<p:txBody>/, "<dgm:t>").replace(/<\/p:txBody>$/, "</dgm:t>");
    const point = sourcePoints.find((p) => p.attributes.modelId === node.modelId) ?? template;
    const prSet = child(point, "prSet");
    // 解決済みの文字書式を再レイアウトで既定の36ptへ戻さない（DiagramMLのcustT）。
    const textProperties: SmartArtXml = {
      name: "prSet",
      namespace: DGM,
      children: prSet?.children ?? [],
      attributes: { ...prSet?.attributes, custT: "1" },
    };
    // xfrmは表示キャッシュの座標。モデルではレイアウト定義に従って再配置できるよう外す。
    const spPr = properties.replace(/<a:xfrm\b[\s\S]*?<\/a:xfrm>/, "");
    pointXml.push(
      `<dgm:pt${attrs({ ...point.attributes, modelId: node.modelId })}>${smartArtXml(textProperties)}<dgm:spPr>${spPr}</dgm:spPr>${textXml}${child(point, "extLst") ? smartArtXml(child(point, "extLst")!) : ""}</dgm:pt>`,
    );
    connect(art.rootModelId, node.modelId, "parOf", i);
    const slot = variant.slots[i]!;
    for (const [j, [id, name]] of [
      [node.shapePresentationId, slot.shape],
      ...(slot.text !== slot.shape ? [[node.textPresentationId, slot.text]] : []),
    ].entries()) {
      const original = sourcePoints.find((p) => p.attributes.modelId === id);
      const sourcePr = child(original, "prSet");
      const pr: SmartArtXml = {
        name: "prSet",
        namespace: DGM,
        children: sourcePr?.children ?? [],
        attributes: {
          ...sourcePr?.attributes,
          presAssocID: node.modelId,
          presName: name!,
          presStyleLbl: sourcePr?.attributes.presStyleLbl ?? (j === 0 ? "vennNode1" : "revTx"),
          presStyleIdx: String(j === 0 ? i : 0),
          presStyleCnt: String(j === 0 ? art.nodes.length : 0),
        },
      };
      pointXml.push(
        `<dgm:pt${attrs({ ...original?.attributes, modelId: id!, type: "pres" })}>${smartArtXml(pr)}<dgm:spPr/>${child(original, "extLst") ? smartArtXml(child(original, "extLst")!) : ""}</dgm:pt>`,
      );
      connect(node.modelId, id!, "presOf", j);
      connect(rootPresId, id!, "presParOf", presOrd++);
    }
    const tx = text.frame;
    const transform = `<dsp:txXfrm${attrs({ rot: tx.rot || undefined, flipH: tx.flipH || undefined, flipV: tx.flipV || undefined })}><a:off x="${tx.x - group.frame.x}" y="${tx.y - group.frame.y}"/><a:ext cx="${tx.cx}" cy="${tx.cy}"/></dsp:txXfrm>`;
    const drawing = xml
      // dsp:CT_ShapeNonVisualはcNvPrとcNvSpPrだけを持つ。p:nvPrはプレゼンテーション専用。
      .replace(/<p:nvPr(?:\/>|>[\s\S]*?<\/p:nvPr>)/, "")
      .replace(/^<p:sp>/, `<p:sp modelId="${escapeAttr(node.shapePresentationId)}">`)
      .replace(/<\/p:sp>$/, `${body}${transform}</p:sp>`)
      .replace(/(<\/?)(?:p:)/g, "$1dsp:");
    drawings.push(drawing);
  }
  const source = art.source.data;
  const rest = elements(source)
    .filter((n) => !["ptLst", "cxnLst"].includes(n.name))
    .map((n) => smartArtXml(modelExtension(n, drawingRelId)))
    .join("");
  const data =
    XML_DECL + smartArtXml(source, `<dgm:ptLst>${pointXml.join("")}</dgm:ptLst><dgm:cxnLst>${connections.join("")}</dgm:cxnLst>${rest}`);
  const drawing = `${XML_DECL}<dsp:drawing xmlns:dsp="${DSP}" xmlns:dgm="${DGM}" ${PML_NS}><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${drawings.join("")}</dsp:spTree></dsp:drawing>`;
  return {
    data,
    drawing,
    layout: XML_DECL + smartArtXml(art.source.layout),
    colors: XML_DECL + smartArtXml(art.source.colors),
    style: XML_DECL + smartArtXml(art.source.style),
  };
}

export const groupWriter: PptxDiagramGroupWriter = {
  extension: SMART_ART_ID,
  dataVersion: 1,
  write(group, writeParts) {
    const keys = ["drawing", "data", "layout", "colors", "style"] as const;
    const types = { data: "diagramData", layout: "diagramLayout", colors: "diagramColors", style: "diagramQuickStyle" };
    const parts = keys.map((key) => ({
      key,
      directory: "diagrams",
      nameHint: key,
      usesDrawing: key === "drawing" || key === "data",
      relation:
        key === "drawing"
          ? "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"
          : `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${types[key]}`,
      contentType:
        key === "drawing"
          ? "application/vnd.ms-office.drawingml.diagramDrawing+xml"
          : `application/vnd.openxmlformats-officedocument.drawingml.${key === "style" ? "diagramStyle" : types[key]}+xml`,
    }));
    return writeParts(parts, (id, drawing) => ({
      parts: smartArtParts(group, drawing, id("drawing")),
      graphic: {
        uri: DIAGRAM_NS,
        xml: `<dgm:relIds xmlns:dgm="${DIAGRAM_NS}" r:dm="${id("data")}" r:lo="${id("layout")}" r:cs="${id("colors")}" r:qs="${id("style")}"/>`,
      },
    }));
  },
};

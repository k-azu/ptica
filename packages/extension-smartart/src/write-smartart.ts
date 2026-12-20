import { type GroupElement, OperationError, type ShapeElement } from "@ptica/core/app-api";
import type { SmartArtXml } from "@ptica/drawingml/diagram";
import type { PptxGraphicPart, PptxPartContext } from "@ptica/ooxml";
import {
  attrs,
  DIAGRAM_NS,
  escapeAttr,
  escapeText,
  xmlNamespaces as NS,
  PML_NS,
  type PptxDiagramGroupWriter,
  XML_DECL,
} from "@ptica/ooxml/adapter";
import { readSmartArt, SMART_ART_ID } from "./binding.ts";

const DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const XML = "http://www.w3.org/XML/1998/namespace";
const elements = (node: SmartArtXml | undefined) => node?.children.filter((n): n is SmartArtXml => typeof n !== "string") ?? [];
const child = (node: SmartArtXml | undefined, name: string) => elements(node).find((n) => n.namespace === DIAGRAM_NS && n.name === name);

/** Collect namespace bindings deterministically across one or more SmartArt XML trees and serialize without duplicating xmlns declarations on children. */
function createSmartArtSerializer(roots: readonly SmartArtXml[]) {
  const namespaces = new Map([
    [DIAGRAM_NS, "dgm"],
    [DSP, "dsp"],
    [NS.drawing, "a"],
    [NS.relationships, "r"],
    [XML, "xml"],
  ]);
  const attributeName = (key: string): [string, string] => {
    const match = /^\{([^}]+)\}(.+)$/.exec(key);
    return match ? [match[1]!, match[2]!] : ["", key];
  };
  const add = (uri: string) => {
    if (uri && !namespaces.has(uri)) namespaces.set(uri, `ns${namespaces.size}`);
  };
  const collectAttributes = (attributes: Record<string, string | undefined>) => {
    for (const [key, value] of Object.entries(attributes)) {
      if (value !== undefined) add(attributeName(key)[0]);
    }
  };
  const visit = (n: SmartArtXml) => {
    add(n.namespace);
    collectAttributes(n.attributes);
    for (const c of elements(n)) visit(c);
  };
  for (const root of roots) visit(root);
  const name = (uri: string, local: string) => {
    if (!/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(local)) throw new OperationError("invalid-smartart", "Invalid SmartArt XML name.");
    return uri ? `${namespaces.get(uri)}:${local}` : local;
  };
  const formatAttributes = (attributes: Record<string, string | undefined>): string =>
    Object.entries(attributes)
      .filter((entry): entry is [string, string] => entry[1] !== undefined)
      .map(([key, value]) => {
        const [uri, local] = attributeName(key);
        return ` ${name(uri, local)}="${escapeAttr(value)}"`;
      })
      .join("");
  const write = (n: SmartArtXml, root = false, childrenXml?: string): string => {
    const tag = name(n.namespace, n.name);
    const ns = root
      ? [...namespaces]
          .filter(([uri]) => uri !== XML)
          .map(([uri, prefix]) => ` xmlns:${prefix}="${escapeAttr(uri)}"`)
          .join("")
      : "";
    const attributes = formatAttributes(n.attributes);
    return `<${tag}${ns}${attributes}>${root && childrenXml !== undefined ? childrenXml : n.children.map((c) => (typeof c === "string" ? escapeText(c) : write(c))).join("")}</${tag}>`;
  };
  return { collectAttributes, formatAttributes, write };
}

/** Preserve auxiliary SmartArt namespaces with deterministic prefixes independent of the input file. */
export function smartArtXml(node: SmartArtXml, childrenXml?: string): string {
  return createSmartArtSerializer([node]).write(node, true, childrenXml);
}

function modelExtension(node: SmartArtXml, relId: string): SmartArtXml {
  return {
    ...node,
    ...(node.namespace === DSP && node.name === "dataModelExt" ? { attributes: { ...node.attributes, relId } } : {}),
    children: node.children.map((c) => (typeof c === "string" ? c : modelExtension(c, relId))),
  };
}

/**
 * Build the drawing cache from regular shapes and text while layering current text and formatting into the data model.
 * The data model names the drawing by its relationship ID, which exists only once the drawing is added.
 */
export function smartArtParts(
  group: GroupElement,
  ctx: Pick<PptxPartContext, "shape" | "text">,
): { data: (drawingRelId: string) => string; drawing: string } {
  const art = readSmartArt(group);
  if (!art) throw new OperationError("not-smartart", "SmartArt data not found.");
  const variant = art.layout.variants.find((v) => v.count === art.nodes.length);
  if (!variant) throw new OperationError("unsupported-smartart-layout", "No layout for this number of SmartArt items.");
  const source = art.source.data;
  const sourcePoints = elements(child(source, "ptLst"));
  const sourceConnections = elements(child(source, "cxnLst"));
  const root = sourcePoints.find((p) => p.attributes.modelId === art.rootModelId);
  const sourceRootPres = sourcePoints.find((p) => child(p, "prSet")?.attributes.presAssocID === art.rootModelId);
  if (!root || !sourceRootPres?.attributes.modelId) throw new OperationError("invalid-smartart", "SmartArt root data point not found.");
  const rootPresId = sourceRootPres.attributes.modelId;
  const template = sourcePoints.find((p) => !p.attributes.type || p.attributes.type === "node");
  if (!template) throw new OperationError("invalid-smartart", "SmartArt data point template not found.");
  const restNodes = elements(source).filter((n) => !["ptLst", "cxnLst"].includes(n.name));
  const serializer = createSmartArtSerializer([source, ...restNodes]);
  const pointXml = [serializer.write(root), serializer.write(sourceRootPres)],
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
    const cxnAttrs: Record<string, string | undefined> = {
      ...original?.attributes,
      modelId: id,
      type,
      srcId,
      destId,
      srcOrd: String(srcOrd),
      destOrd: "0",
      ...(type !== "parOf" ? { presId: art.layoutId } : {}),
    };
    serializer.collectAttributes(cxnAttrs);
    connections.push(`<dgm:cxn${serializer.formatAttributes(cxnAttrs)}/>`);
    if (original && type === "parOf")
      for (const transition of sourcePoints.filter(
        (p) => p.attributes.cxnId === id && ["parTrans", "sibTrans"].includes(p.attributes.type ?? ""),
      ))
        pointXml.push(serializer.write(transition));
  };
  for (const [i, node] of art.nodes.entries()) {
    const shape = group.children.find((el) => el.id === node.shapeId) as ShapeElement;
    const text = group.children.find((el) => el.id === node.textId) as ShapeElement;
    if (shape?.type !== "shape" || text?.type !== "shape" || !text.text)
      throw new OperationError("invalid-smartart", "SmartArt shape or text not found.");
    const relative = { ...shape, frame: { ...shape.frame, x: shape.frame.x - group.frame.x, y: shape.frame.y - group.frame.y } };
    const xml = ctx.shape(relative);
    const properties = /<p:spPr>([\s\S]*?)<\/p:spPr>/.exec(xml)?.[1];
    if (properties === undefined) throw new OperationError("invalid-smartart", "Cannot export SmartArt shape formatting.");
    const body = ctx.text(text);
    const textXml = body.replace(/^<p:txBody>/, "<dgm:t>").replace(/<\/p:txBody>$/, "</dgm:t>");
    const point = sourcePoints.find((p) => p.attributes.modelId === node.modelId) ?? template;
    const prSet = child(point, "prSet");
    // DiagramML custT keeps resolved typography from reverting to the default 36pt on relayout.
    const textProperties: SmartArtXml = {
      name: "prSet",
      namespace: DIAGRAM_NS,
      children: prSet?.children ?? [],
      attributes: { ...prSet?.attributes, custT: "1" },
    };
    // Strip xfrm from the model so relayout can recompute coordinates while the drawing cache keeps them.
    const spPr = properties.replace(/<a:xfrm\b[\s\S]*?<\/a:xfrm>/, "");
    const pointAttrs: Record<string, string | undefined> = { ...point.attributes, modelId: node.modelId };
    serializer.collectAttributes(pointAttrs);
    const pointExt = child(point, "extLst");
    pointXml.push(
      `<dgm:pt${serializer.formatAttributes(pointAttrs)}>${serializer.write(textProperties)}<dgm:spPr>${spPr}</dgm:spPr>${textXml}${pointExt ? serializer.write(pointExt) : ""}</dgm:pt>`,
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
        namespace: DIAGRAM_NS,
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
      const presAttrs: Record<string, string | undefined> = { ...original?.attributes, modelId: id!, type: "pres" };
      serializer.collectAttributes(presAttrs);
      const presExt = child(original, "extLst");
      pointXml.push(
        `<dgm:pt${serializer.formatAttributes(presAttrs)}>${serializer.write(pr)}<dgm:spPr/>${presExt ? serializer.write(presExt) : ""}</dgm:pt>`,
      );
      connect(node.modelId, id!, "presOf", j);
      connect(rootPresId, id!, "presParOf", presOrd++);
    }
    const tx = text.frame;
    const transform = `<dsp:txXfrm${attrs({ rot: tx.rot || undefined, flipH: tx.flipH || undefined, flipV: tx.flipV || undefined })}><a:off x="${tx.x - group.frame.x}" y="${tx.y - group.frame.y}"/><a:ext cx="${tx.cx}" cy="${tx.cy}"/></dsp:txXfrm>`;
    const cNvPr =
      /<p:cNvPr\b[^>]*\/>/.exec(xml)?.[0].replace(/^<p:/, "<dsp:") ?? `<dsp:cNvPr id="${i + 2}" name="${escapeAttr(shape.name)}"/>`;
    const drawing = xml.startsWith("<p:sp>")
      ? xml
          // dsp:CT_ShapeNonVisual only permits cNvPr and cNvSpPr; p:nvPr belongs to PresentationML.
          .replace(/<p:nvPr(?:\/>|>[\s\S]*?<\/p:nvPr>)/, "")
          .replace(/^<p:sp>/, `<p:sp modelId="${escapeAttr(node.shapePresentationId)}">`)
          .replace(/<\/p:sp>$/, `${body}${transform}</p:sp>`)
          .replace(/(<\/?)(?:p:)/g, "$1dsp:")
      : `<dsp:sp modelId="${escapeAttr(node.shapePresentationId)}"><dsp:nvSpPr>${cNvPr}<dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>${properties}</dsp:spPr>${body.replace(/(<\/?)(?:p:)/g, "$1dsp:")}${transform}</dsp:sp>`;
    drawings.push(drawing);
  }
  const data = (drawingRelId: string) => {
    const rest = restNodes.map((n) => serializer.write(modelExtension(n, drawingRelId))).join("");
    return (
      XML_DECL +
      serializer.write(source, true, `<dgm:ptLst>${pointXml.join("")}</dgm:ptLst><dgm:cxnLst>${connections.join("")}</dgm:cxnLst>${rest}`)
    );
  };
  const drawing = `${XML_DECL}<dsp:drawing xmlns:dsp="${DSP}" xmlns:dgm="${DIAGRAM_NS}" ${PML_NS}><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${drawings.join("")}</dsp:spTree></dsp:drawing>`;
  return { data, drawing };
}

const DRAWINGML = "application/vnd.openxmlformats-officedocument.drawingml";
/** The relationship type and content type of each definition part. */
const DEFINITIONS = {
  layout: ["diagramLayout", "diagramLayout"],
  colors: ["diagramColors", "diagramColors"],
  style: ["diagramQuickStyle", "diagramStyle"],
} as const;

export const groupWriter: PptxDiagramGroupWriter = {
  extension: SMART_ART_ID,
  dataVersion: 1,
  write(group, context) {
    const art = readSmartArt(group);
    if (!art) throw new OperationError("not-smartart", "SmartArt data not found.");
    const part = (nameHint: string, contentType: string, data: PptxGraphicPart["data"]): PptxGraphicPart => ({
      directory: "diagrams",
      nameHint,
      extension: "xml",
      contentType,
      data,
    });
    // The drawing and the data model each write the shapes, so that each part holds the relationships of its own XML.
    const drawing = context.relate(
      "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing",
      part("drawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml", (xml) => smartArtParts(group, xml).drawing),
    );
    const data = context.relate(
      `${NS.relationships}/diagramData`,
      part("data", `${DRAWINGML}.diagramData+xml`, (xml) => smartArtParts(group, xml).data(drawing)),
    );
    const [layout, colors, style] = (["layout", "colors", "style"] as const).map((key) =>
      context.relate(
        `${NS.relationships}/${DEFINITIONS[key][0]}`,
        part(key, `${DRAWINGML}.${DEFINITIONS[key][1]}+xml`, XML_DECL + smartArtXml(art.source[key])),
      ),
    );
    return {
      uri: DIAGRAM_NS,
      xml: `<dgm:relIds xmlns:dgm="${DIAGRAM_NS}" r:dm="${data}" r:lo="${layout}" r:cs="${colors}" r:qs="${style}"/>`,
    };
  },
};

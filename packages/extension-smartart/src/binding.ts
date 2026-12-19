import type { ExtensionOptions, GroupBinding, GroupElement } from "@ptica/core/app-api";
import { validCompositeLayout } from "@ptica/drawingml/diagram";
import type { DiagramData } from "./schema.ts";
import { schemaChecks } from "./schema-checks.generated.ts";

export type SmartArt = Omit<DiagramData, "nodes"> & { nodes: (DiagramData["nodes"][number] & { shapeId: string; textId: string })[] };
export const SMART_ART_ID = "ptica.smartArt";

export function bindSmartArt(art: SmartArt): GroupBinding {
  const elements: Record<string, string> = {};
  const nodes = art.nodes.map(({ shapeId, textId, ...node }) => {
    elements[`shape:${node.modelId}`] = shapeId;
    elements[`text:${node.modelId}`] = textId;
    return node;
  });
  return { extension: SMART_ART_ID, dataVersion: 1, data: { ...art, nodes }, elements };
}

const isDiagramData = (data: unknown): data is DiagramData => schemaChecks.diagram(data);

export function readSmartArt(group: GroupElement): SmartArt | undefined {
  const binding = group.binding;
  if (binding?.extension !== SMART_ART_ID || binding.dataVersion !== 1 || !isDiagramData(binding.data)) return undefined;
  const data = binding.data;
  const nodes: SmartArt["nodes"] = [];
  for (const node of data.nodes) {
    const shapeId = binding.elements[`shape:${node.modelId}`],
      textId = binding.elements[`text:${node.modelId}`];
    if (!shapeId || !textId) return undefined;
    nodes.push({ ...node, shapeId, textId });
  }
  if (Object.keys(binding.elements).length !== nodes.length * 2) return undefined;
  return { ...data, nodes };
}

export function smartArtTextIds(group: GroupElement): Set<string> | undefined {
  const art = readSmartArt(group);
  return art && new Set(art.nodes.map((node) => node.textId));
}

function validateGroup(group: GroupElement): string[] {
  const art = readSmartArt(group);
  if (!art) return ["The SmartArt data or its references to child elements are invalid."];
  const used = new Set<string>(),
    modelIds = new Set<string>([art.rootModelId]);
  const children = new Map(group.children.map((child) => [child.id, child]));
  let invalid = false;
  for (const node of art.nodes) {
    const shape = children.get(node.shapeId),
      text = children.get(node.textId);
    if (
      shape?.type !== "shape" ||
      text?.type !== "shape" ||
      !text.text ||
      used.has(node.shapeId) ||
      used.has(node.textId) ||
      node.shapeId === node.textId ||
      [node.modelId, node.shapePresentationId, node.textPresentationId].some((id) => modelIds.has(id)) ||
      new Set([node.modelId, node.shapePresentationId, node.textPresentationId]).size !== 3
    )
      invalid = true;
    used.add(node.shapeId);
    used.add(node.textId);
    modelIds.add(node.modelId);
    modelIds.add(node.shapePresentationId);
    modelIds.add(node.textPresentationId);
  }
  if (used.size !== group.children.length || !validCompositeLayout(art.layout, art.nodes.length, group.frame)) invalid = true;

  return invalid ? ["The SmartArt data points, shapes, and text do not match the layout definition."] : [];
}
export const smartArtModel: ExtensionOptions = { groups: [{ id: SMART_ART_ID, version: 1, validate: validateGroup }] };

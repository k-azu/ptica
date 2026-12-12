import type { Deck, GroupElement, Operation, ShapeElement } from "@ptica/core/app-api";
import { createParagraph, createTextRun, locateElement, OperationError } from "@ptica/core/app-api";
import { shapeTextRect } from "@ptica/core/engine";
import { Value } from "typebox/value";
import { bindSmartArt, readSmartArt, type SmartArt } from "./binding.ts";
import { smartArtCompositeFrames } from "./smartart-layout.ts";

function diagram(deck: Deck, id: string): GroupElement & { smartArt: SmartArt } {
  const element = locateElement(deck, id)?.element;
  const smartArt = element?.type === "group" ? readSmartArt(element) : undefined;
  if (element?.type !== "group" || !smartArt) throw new OperationError("not-smartart", "Editable SmartArt not found.");
  return { ...element, smartArt };
}

function reflow(group: GroupElement & { smartArt: SmartArt }): GroupElement {
  const frames = smartArtCompositeFrames(group.smartArt.layout, group.smartArt.nodes.length, group.frame);
  const variant = group.smartArt.layout.variants.find((v) => v.count === group.smartArt.nodes.length)!;
  const elements = new Map(group.children.map((el) => [el.id, el]));
  const children = group.smartArt.nodes.flatMap((node, i) => {
    const slot = variant.slots[i];
    const shape = elements.get(node.shapeId),
      text = elements.get(node.textId);
    const shapeFrame = slot && frames.get(slot.shape),
      textFrame = slot && frames.get(slot.text);
    if (shape?.type !== "shape" || text?.type !== "shape" || !shapeFrame || !textFrame)
      throw new OperationError("invalid-smartart", "Cannot match SmartArt shapes and text to the layout definition.");
    // 本文ノードが図形全体と同じ矩形なら、PowerPointは図形の内接文字領域を使う。
    // 独立した本文矩形が宣言されている場合は、その矩形をそのまま保持する。
    const sameFrame = (["x", "y", "cx", "cy"] as const).every((key) => shapeFrame[key] === textFrame[key]);
    const rect = sameFrame ? shapeTextRect({ ...shape, frame: shapeFrame }) : undefined;
    const resolvedTextFrame = rect
      ? { x: shapeFrame.x + Math.round(rect.x), y: shapeFrame.y + Math.round(rect.y), cx: Math.round(rect.cx), cy: Math.round(rect.cy) }
      : textFrame;
    return [
      { ...shape, frame: { ...shape.frame, x: shapeFrame.x, y: shapeFrame.y, cx: shapeFrame.cx, cy: shapeFrame.cy } },
      {
        ...text,
        frame: { ...text.frame, x: resolvedTextFrame.x, y: resolvedTextFrame.y, cx: resolvedTextFrame.cx, cy: resolvedTextFrame.cy },
      },
    ];
  });
  const { smartArt, ...base } = group;
  return { ...base, binding: bindSmartArt(smartArt), children };
}

function update(group: GroupElement): Operation {
  return { type: "setElementProps", elementId: group.id, props: { binding: group.binding!, children: group.children } };
}

/** モデル内で一意な再現可能ID。OfficeのST_ModelIdはGUIDを受け付ける。 */
function modelId(seed: string): string {
  let hex = "";
  for (let salt = 0; salt < 4; salt++) {
    let hash = 2166136261 ^ salt;
    for (const c of seed) hash = Math.imul(hash ^ c.codePointAt(0)!, 16777619);
    hex += (hash >>> 0).toString(16).padStart(8, "0");
  }
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`.toUpperCase();
}

/** 項目を増やし、原本に宣言された項目数別の配置へ更新する。idは新しい図形と本文のIDの接頭辞。 */
export function insertSmartArtNode(deck: Deck, elementId: string, id: string, index: number, text: string): Operation[] {
  const group = diagram(deck, elementId),
    smartArt = Value.Clone(group.smartArt);
  if (smartArt.nodes.length >= smartArt.layout.maxChildren)
    throw new OperationError("smartart-node-limit", "The SmartArt layout has reached its item limit.");
  if (!Number.isInteger(index) || index < 0 || index > smartArt.nodes.length)
    throw new OperationError("invalid-index", "Invalid SmartArt insertion position.");
  const template = smartArt.nodes[Math.max(0, index - 1)]!;
  const shape = Value.Clone(group.children.find((el) => el.id === template.shapeId)!) as ShapeElement;
  const body = Value.Clone(group.children.find((el) => el.id === template.textId)!) as ShapeElement;
  if (shape?.type !== "shape" || body?.type !== "shape" || !body.text)
    throw new OperationError("invalid-smartart", "SmartArt style template not found.");
  shape.id = `${id}-shape`;
  body.id = `${id}-text`;
  shape.name = text;
  body.name = text;
  const { inlines, ...paragraph } = body.text.paragraphs[0]!;
  const style = inlines[0]?.style ?? paragraph.endStyle;
  body.text = { ...body.text, paragraphs: text.split("\n").map((line) => createParagraph([createTextRun(line, style)], paragraph)) };
  // 型以外の属性は複製せず、ネイティブなデータ点との対応を新しく作る。
  const seed = `${elementId}:${id}`;
  const node = {
    modelId: modelId(seed),
    shapeId: shape.id,
    textId: body.id,
    shapePresentationId: modelId(`${seed}:shape`),
    textPresentationId: modelId(`${seed}:text`),
  };
  if (smartArt.nodes.some((n) => n.modelId === node.modelId))
    throw new OperationError("duplicate-id", "A SmartArt item with this ID already exists.");
  smartArt.nodes.splice(index, 0, node);
  return [update(reflow({ ...group, smartArt, children: [...group.children, shape, body] }))];
}

/** 指定したデータ点を削除し、残りの項目を自動配置する。 */
export function deleteSmartArtNode(deck: Deck, elementId: string, modelId: string): Operation[] {
  const group = diagram(deck, elementId),
    smartArt = Value.Clone(group.smartArt);
  const node = smartArt.nodes.find((n) => n.modelId === modelId);
  if (!node) throw new OperationError("not-found", "SmartArt item not found.");
  if (smartArt.nodes.length === 1) throw new OperationError("smartart-node-limit", "SmartArt requires at least one item.");
  smartArt.nodes = smartArt.nodes.filter((n) => n !== node);
  const remaining = reflow({ ...group, smartArt });
  return [{ type: "deleteElement", elementId: node.shapeId }, { type: "deleteElement", elementId: node.textId }, update(remaining)];
}

/** データ点の順序を変え、項目の書式と本文を保って配置する。 */
export function moveSmartArtNode(deck: Deck, elementId: string, modelId: string, index: number): Operation[] {
  const group = diagram(deck, elementId),
    smartArt = Value.Clone(group.smartArt);
  const from = smartArt.nodes.findIndex((n) => n.modelId === modelId);
  if (from < 0) throw new OperationError("not-found", "SmartArt item not found.");
  if (!Number.isInteger(index) || index < 0 || index >= smartArt.nodes.length)
    throw new OperationError("invalid-index", "Invalid SmartArt move destination.");
  smartArt.nodes.splice(index, 0, smartArt.nodes.splice(from, 1)[0]!);
  return [update(reflow({ ...group, smartArt }))];
}

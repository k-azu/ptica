import type { Frame, GroupElement } from "@ptica/core";
import { createParagraph, createShape, createTextBody, createTextBox, createTextRun, OperationError } from "@ptica/core";
import { createVennDefinition, VENN_LAYOUT_ID } from "@ptica/drawingml/diagram";
import { bindSmartArt, type SmartArt } from "./binding.ts";
import { smartArtCompositeFrames } from "./smartart-layout.ts";

export { VENN_LAYOUT_ID } from "@ptica/drawingml/diagram";

/** 取り込み元を必要としない、ネイティブSmartArtのベン図を作る。 */
export function createVennDiagram(id: string, frame: Frame, texts: readonly string[] = ["項目1", "項目2", "項目3"]): GroupElement {
  if (texts.length < 1 || texts.length > 7) throw new OperationError("invalid-smartart", "Specify 1–7 Venn diagram items.");
  if (id.length > 110) throw new OperationError("invalid-id", "Venn diagram ID is too long.");
  const { layout, source, accents } = createVennDefinition();
  const art: SmartArt = {
    layoutId: VENN_LAYOUT_ID,
    rootModelId: "0",
    layout,
    nodes: texts.map((_, i) => ({
      modelId: String(i + 1),
      shapeId: `${id}-shape-${i + 1}`,
      textId: `${id}-text-${i + 1}`,
      shapePresentationId: String(1000 + i * 2),
      textPresentationId: String(1001 + i * 2),
    })),
    source,
  };
  const frames = smartArtCompositeFrames(layout, texts.length, frame),
    variant = layout.variants[texts.length - 1]!;
  return {
    type: "group",
    id,
    name: "ベン図",
    role: "none",
    description: "",
    frame: { ...frame },
    binding: bindSmartArt(art),
    children: art.nodes.flatMap((node, i) => [
      createShape(node.shapeId, "ellipse", frames.get(variant.slots[i]!.shape)!, {
        name: Array.from(texts[i]!).slice(0, 128).join(""),
        fill: { kind: "solid", color: { kind: "theme", value: accents[i % accents.length]!, alpha: 50000 } },
      }),
      createTextBox(
        node.textId,
        frames.get(variant.slots[i]!.text)!,
        createTextBody(
          texts[i]!.split(/\r\n|\r|\n/).map((text) => createParagraph([createTextRun(text)], { align: "center" })),
          { anchor: "middle" },
        ),
      ),
    ]),
  };
}

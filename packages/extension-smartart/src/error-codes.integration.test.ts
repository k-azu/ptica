// The SmartArt writer refuses a group whose SmartArt data it cannot write with a code, which export gives as the cause of
// the group's diagnostic.
import type { Deck, GroupElement } from "@ptica/core/app-api";
import type { SmartArtXml } from "@ptica/drawingml/diagram";
import { bindSmartArt, readSmartArt, type SmartArt, smartArtExtension } from "@ptica/extension-smartart";
import { DeckValidationError } from "@ptica/ooxml";
import { writePptx } from "@ptica/ooxml/engine";
import { expect, it } from "vitest";
import { smartArtDeck } from "../../ooxml/examples/smartart-deck.ts";

const elements = (node: SmartArtXml) => node.children.filter((n): n is SmartArtXml => typeof n !== "string");
type Edit = (art: SmartArt) => GroupElement["binding"] | undefined;
/** Export the example deck with the SmartArt data of its group changed by edit, which may return a binding of its own. */
function exported(edit: Edit): unknown {
  const deck = smartArtDeck() as unknown as Deck;
  const group = deck.slides[0]!.elements[0] as GroupElement;
  const art = structuredClone(readSmartArt(group)!);
  group.binding = edit(art) ?? bindSmartArt(art);
  // The checks of the document and of the SmartArt extension refuse such a group before export calls the writer, so a
  // host reaches the writer's own checks only when it skips them.
  try {
    writePptx(deck, {}, { groupWriter: smartArtExtension.export.groupWriter, validateDocument: () => [] });
  } catch (error) {
    return error;
  }
  throw new Error("Expected export to fail.");
}

it.each<[string, string, string, Edit]>([
  ["data that is not SmartArt data", "not-smartart", "SmartArt data not found.", (art) => ({ ...bindSmartArt(art), data: { nodes: [] } })],
  [
    "a number of items that its layout has no variant for",
    "unsupported-smartart-layout",
    "No layout for this number of SmartArt items.",
    (art) => {
      art.layout.variants = art.layout.variants.filter((variant) => variant.count !== art.nodes.length);
    },
  ],
  [
    "a root that its data model does not have",
    "invalid-smartart",
    "SmartArt root data point not found.",
    (art) => {
      art.rootModelId = "{00000000-0000-0000-0000-000000000000}";
    },
  ],
  [
    "a data model without a point to copy for new items",
    "invalid-smartart",
    "SmartArt data point template not found.",
    (art) => {
      const points = elements(art.source.data).find((n) => n.name === "ptLst")!;
      points.children = elements(points).filter((p) => p.attributes.type && p.attributes.type !== "node");
    },
  ],
  [
    "an item whose shape the group does not have",
    "invalid-smartart",
    "SmartArt shape or text not found.",
    (art) => {
      art.nodes[0]!.shapeId = "missing";
    },
  ],
  [
    "an XML name it cannot write",
    "invalid-smartart",
    "Invalid SmartArt XML name.",
    (art) => {
      art.source.data.children.push({ name: "bad name", namespace: "", attributes: {}, children: [] });
    },
  ],
])("names the code of %s", (_, code, message, edit) => {
  const error = exported(edit);
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as Error).cause).toEqual(expect.objectContaining({ name: "OperationError", code, message }));
});

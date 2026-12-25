import { contentFrame, type Deck, locateElement, slideSpace } from "@ptica/core/engine";
import { expect, it } from "vitest";
import { groupEditsDeck } from "../../../tests/fixtures/group-edits-deck.ts";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";

/** Where the shapes are on the slide, whatever the groups around them, in units of 0.001 cm and 0.01 degrees. */
function placed(deck: Deck): Record<string, unknown> {
  const ids: string[] = [];
  const visit = (elements: Deck["slides"][number]["elements"]) => {
    for (const element of elements) element.type === "group" ? visit(element.children) : ids.push(element.id);
  };
  visit(deck.slides[0]!.elements);
  return Object.fromEntries(
    ids.map((id, i) => {
      const { element } = locateElement(slideSpace(deck, [id]).deck, id)!;
      const { x, y, cx, cy, rot, flipH, flipV } = contentFrame(element);
      return [`${i} ${element.name}`, [...[x, y, cx, cy].map((value) => Math.round(value / 360)), Math.round(rot / 600), flipH, flipV]];
    }),
  );
}

it("writes a group with the place and the size that its changed children give it", async () => {
  const deck = groupEditsDeck();
  const { data } = await exportPptx(deck);
  const imported = importPptx(data);
  expect(placed(imported.deck)).toEqual(placed(deck));
  // The box of each group in the file is what a person sees, since its frame in the document does not follow the children.
  const [group] = imported.deck.slides[0]!.elements,
    [source] = deck.slides[0]!.elements;
  const { x, y, cx, cy, rot } = contentFrame(source!);
  expect(group!.frame).toMatchObject({ x, y, cx, cy, rot });
  expect(source!.frame).not.toEqual(contentFrame(source!));
});

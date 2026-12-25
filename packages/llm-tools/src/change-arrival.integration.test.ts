// What the event of a change says that the write did besides the content of the slides, which are still there to look at.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { type ChangeLogEvent, createDeckTools } from "./index.ts";

function arrival(edits: (deck: ReturnType<typeof createEmptyDeck>) => unknown[]): Omit<NonNullable<ChangeLogEvent["arrived"]>, "id"> {
  const deck = createEmptyDeck();
  deck.slides = ["s1", "s2"].map((id) => createSlide(id));
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  tools.execute("read_deck", { includeDesigns: true });
  for (const { id } of deck.slides) tools.execute("read_deck", { slideId: id });
  let arrived: ChangeLogEvent["arrived"];
  tools.changes.subscribe((event) => (arrived = event.arrived));
  toolValue(tools.execute("edit_deck", { baseVersion: 0, title: "Change", edits: edits(deck) }));
  const { id: _, ...rest } = arrived!;
  return rest;
}

it.each([
  ["a new slide", () => [{ type: "insertSlide", index: 1, slide: createSlide("new") }], { slides: ["new"], elsewhere: false }],
  ["notes", () => [{ type: "setSpeakerNotes", slideId: "s1", text: "Notes" }], { slides: ["s1"], elsewhere: false }],
  [
    "a shape and the theme",
    ({ theme }: ReturnType<typeof createEmptyDeck>) => [
      { type: "addShape", slideId: "s2", id: "box", geometry: "rect", rect: { x: 0, y: 0, width: 50, height: 50 } },
      { type: "setDeckProps", props: { theme: { ...theme, colors: { ...theme.colors, accent1: "FF0000" } } } },
    ],
    { slides: ["s2"], elsewhere: true },
  ],
  ["a slide that is gone", () => [{ type: "deleteSlide", slideId: "s2" }], { slides: [], elsewhere: true }],
  ["the order of the slides", () => [{ type: "moveSlide", slideId: "s2", index: 0 }], { slides: [], elsewhere: true }],
] as const)("says where to look for %s", (_, edits, expected) => {
  expect(arrival(edits)).toEqual(expected);
});

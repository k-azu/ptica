// Links from text to slides of the document: PPTX refers to the part of the slide, and the document to its ID.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
} from "@ptica/core/engine";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";

const box = (...links: string[]) =>
  createTextBox(
    "box",
    createFrame(0, 0, 3000000, 1000000),
    createTextBody([createParagraph(links.map((slideId) => createTextRun(`→${slideId}`, { link: { slideId } })))]),
  );
const sample = (...links: string[]): Deck => ({
  ...createEmptyDeck(),
  slides: [createSlide("first", [box(...links)]), createSlide("second"), createSlide("third")],
});
const linksOf = (deck: Deck, index = 0) => {
  const element = deck.slides[index]!.elements[0]!;
  if (element.type !== "shape") throw new Error("not a text box");
  return element.text!.paragraphs[0]!.inlines.map((inline) => inline.style.link);
};
const part = (data: Uint8Array, path: string) => strFromU8(unzipSync(data)[path]!);

it("comes back from PPTX with the links to the same slides", async () => {
  const { data, diagnostics } = await exportPptx(sample("third", "third", "first"));
  expect(diagnostics).toEqual([]);
  const rels = part(data, "ppt/slides/_rels/slide1.xml.rels");
  expect(rels.match(/relationships\/slide" Target="[^"]*"/g)).toEqual([
    'relationships/slide" Target="../slides/slide3.xml"',
    'relationships/slide" Target="../slides/slide1.xml"',
  ]);
  expect(part(data, "ppt/slides/slide1.xml")).toMatch(/<a:hlinkClick r:id="[^"]+" action="ppaction:\/\/hlinksldjump"\/>/);
  const { deck, diagnostics: reported } = importPptx(data);
  expect(reported.filter(({ code }) => code === "unsupported-link")).toEqual([]);
  const [first, , third] = deck.slides.map(({ id }) => id);
  expect(linksOf(deck)).toEqual([{ slideId: third }, { slideId: third }, { slideId: first }]);
});

it("follows a slide that moved", async () => {
  const editor = new Editor(sample("third"));
  editor.transact({ operations: [{ type: "moveSlide", slideId: "third", index: 0 }] });
  const { deck } = importPptx((await exportPptx(editor.deck)).data);
  expect(linksOf(deck, 1)).toEqual([{ slideId: deck.slides[0]!.id }]);
});

it("leaves out a link to a slide that is gone, and says it once for a slide", async () => {
  const { data, diagnostics } = await exportPptx(sample("gone", "gone"));
  expect(diagnostics).toEqual([expect.objectContaining({ severity: "warning", code: "link-target-missing", path: ["slides", 0] })]);
  expect(part(data, "ppt/slides/slide1.xml")).not.toContain("hlinkClick");
  expect(linksOf(importPptx(data).deck)[0]).toBeUndefined();
});

it("does not take another action for a link to the slide that it names", async () => {
  const { data } = await exportPptx(sample("third"));
  const parts = unzipSync(data);
  const path = "ppt/slides/slide1.xml";
  parts[path] = strToU8(strFromU8(parts[path]!).replace("ppaction://hlinksldjump", "ppaction://hlinkshowjump?jump=nextslide"));
  const { deck, diagnostics } = importPptx(zipSync(parts));
  expect(linksOf(deck)).toEqual([undefined]);
  expect(diagnostics.map(({ code }) => code)).toContain("unsupported-link");
});

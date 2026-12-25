import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";

it("keeps text and bullets that follow the fonts of the theme following them through a PPTX file", async () => {
  const major = { kind: "theme", value: "major" } as const,
    minor = { kind: "theme", value: "minor" } as const;
  const fonts = { latin: major, eastAsian: minor };
  const deck = createEmptyDeck();
  const paragraph = createParagraph([createTextRun("見出し Title", { fonts })], {
    bullet: { kind: "char", char: "→", font: major, size: 100000 },
  });
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 2000000, 1000000), createTextBody([paragraph]))]));
  const xml = String((await exportPptxParts(deck)).data.get("ppt/slides/slide1.xml"));
  expect(xml).toContain('<a:latin typeface="+mj-lt"/><a:ea typeface="+mn-ea"/>');
  expect(xml).toContain('<a:buFont typeface="+mj-lt"/>');
  const [read] = (importPptx((await exportPptx(deck)).data).deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs;
  expect(read!.inlines[0]!.style.fonts).toEqual(fonts);
  expect(read!.bullet).toMatchObject({ char: "→", font: major });
});

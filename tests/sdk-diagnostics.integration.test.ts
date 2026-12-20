// The Office drawing checks a document with the checks of the core again. The SDK reports what the core finds once: an
// import counts its occurrences for the host to show, and rendering joins the messages of errors.

import { createEmptyDeck, createFrame, createParagraph, createShape, createSlide, createTextBody, createTextRun } from "@ptica/core";
import { officeExtension } from "@ptica/extension-office";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, it } from "vitest";

it("counts a finding of the core once when the Office drawing checks the imported document again", async () => {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("label")])]);
  deck.slides.push(createSlide("s", [createShape("line", "line", createFrame(0, 0, 3000000, 0), { text })]));
  const { data } = await createSlideSdk().exportPptx(deck);
  const count = (diagnostics: { code: string; count?: number }[]) => diagnostics.find((d) => d.code === "line-with-text")?.count;
  const core = count(createSlideSdk().importPptx(data).diagnostics);
  expect(core).toBeGreaterThan(0);
  expect(count(createSlideSdk(officeExtension).importPptx(data).diagnostics)).toBe(core);
});

it("checks a document for rendering with each finding once", () => {
  const sdk = createRenderSdk(officeRenderExtension);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a"), createSlide("b"));
  deck.sections = [{ id: "part", name: "Part", slideIds: ["a"] }];
  const errors = sdk.renderOptions().validateDocument!(sdk.drawingDocument(deck)).filter((d) => d.severity === "error");
  // Sections that leave out slide b are the one finding, which the core and the Office drawing each make.
  expect(errors.map((d) => d.code)).toEqual(["section-order"]);
});

import { createFrame, createImage, points } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { templateDeck } from "../../apps/vscode/src/document-template.ts";
import { documentWorkspace, imageSize } from "./documents.ts";
import { phrases } from "./language.ts";
import { fixture, grade } from "./tasks.ts";

it("accepts only the renamed heading in the closed report, in the language of the request", () => {
  const before = documentWorkspace("closed-document", fixture("closed-document")).documents[1]!.deck;
  const after = structuredClone(before);
  const heading = after.slides[0]!.elements.find((el) => el.id === "heading");
  const run = heading?.type === "shape" ? heading.text?.paragraphs[0]?.inlines[0] : undefined;
  if (run?.type !== "text") throw new Error("Expected a heading.");
  expect(grade("closed-document", before, after)).not.toEqual([]);
  run.text = "Support review";
  expect(grade("closed-document", before, after)).toEqual([]);
  expect(grade("closed-document", before, after, "ja")).not.toEqual([]);
  run.text = phrases.ja.reviewHeading;
  expect(grade("closed-document", before, after, "ja")).toEqual([]);
  run.style.bold = true;
  expect(grade("closed-document", before, after, "ja")).not.toEqual([]);
});

it("requires the workspace image, whole and in proportion, on the otherwise unchanged template", () => {
  const before = templateDeck("standard");
  const place = (frame = createFrame(points(120), points(60), points(320), points(240))) => {
    const after = structuredClone(before);
    after.assets.push({
      id: "photo",
      kind: "image",
      uri: "asset:photo",
      mimeType: "image/png",
      pixelWidth: imageSize.width,
      pixelHeight: imageSize.height,
    });
    const image = createImage("team", "photo", frame);
    after.slides[0]!.elements.push(image);
    return { after, image };
  };
  const { after, image } = place();
  expect(grade("create-with-image", before, after)).toEqual([]);
  expect(grade("create-with-image", before, before)).toEqual(["Place exactly one image on the slide."]);
  // Stretched to the slide's width.
  expect(grade("create-with-image", before, place(createFrame(0, 0, before.slideSize.cx, points(240))).after)).toEqual([
    "Keep the image's proportions.",
  ]);
  expect(grade("create-with-image", before, place(createFrame(points(900), points(60), points(320), points(240))).after)).toEqual([
    "Place the image inside the slide.",
  ]);
  image.crop = { ...image.crop, left: 10000 };
  const clipped = ["Show the whole image, without cropping it or clipping it to a shape."];
  expect(grade("create-with-image", before, after)).toEqual(clipped);
  image.crop.left = 0;
  // An ellipse hides the corners of an uncropped image.
  image.geometry = "ellipse";
  expect(grade("create-with-image", before, after)).toEqual(clipped);
  image.geometry = "rect";
  expect(grade("create-with-image", before, after)).toEqual([]);
  after.assets[0]!.pixelWidth = imageSize.width * 2;
  expect(grade("create-with-image", before, after)).toEqual(["Place the workspace image."]);
  after.assets[0]!.pixelWidth = imageSize.width;
  after.slides[0]!.hidden = true;
  expect(grade("create-with-image", before, after)).toEqual(["Keep the rest of the template unchanged."]);
});

// The published definition, input check and default placement of propose_image. It reads no files, so every host shares
// it, including the headless page of the evaluation.
import { createFrame, type Deck, type ImageAsset, points } from "@ptica/extension-office/model";
import { type Static, Type } from "typebox";
import { checkInput, publicSchema } from "./tool-input.ts";

const imageFields = {
  baseVersion: Type.Integer({ minimum: 0 }),
  slideId: Type.String({ minLength: 1 }),
  path: Type.String({ minLength: 1, pattern: "\\S" }),
  id: Type.Optional(Type.String({ minLength: 1, maxLength: 128, pattern: "^[A-Za-z0-9._:-]+$" })),
  label: Type.Optional(Type.String({ minLength: 1, maxLength: 256 })),
  proposalId: Type.Optional(Type.String()),
  mode: Type.Optional(
    Type.Enum(["contain", "cover"], {
      description:
        "How the image fills frame when crop is omitted. contain shows the whole image (default). cover center-crops it to fill the frame.",
    }),
  ),
  crop: Type.Optional(
    Type.Object(
      {
        x: Type.Number({ minimum: 0 }),
        y: Type.Number({ minimum: 0 }),
        width: Type.Number({ exclusiveMinimum: 0 }),
        height: Type.Number({ exclusiveMinimum: 0 }),
      },
      {
        additionalProperties: false,
        description:
          "Visible region in original image pixels from the top-left. Fit the region proportionally in frame without importing a new cropped image.",
      },
    ),
  ),
  frame: Type.Optional(
    Type.Object(
      {
        x: Type.Number({ minimum: -16128, maximum: 16128 }),
        y: Type.Number({ minimum: -16128, maximum: 16128 }),
        width: Type.Number({ exclusiveMinimum: 0, maximum: 4032 }),
        height: Type.Number({ exclusiveMinimum: 0, maximum: 4032 }),
      },
      {
        additionalProperties: false,
        description:
          "Box in points for the image. The image keeps its proportions, so with contain it is centered in the box and may be smaller in one direction.",
      },
    ),
  ),
};
/** The request to insert an image, without the document. */
const ImageProposal = Type.Object(imageFields, { additionalProperties: false });
export type ImageProposalInput = Static<typeof ImageProposal>;

export const ProposeImageInput = Type.Object({ document: Type.String(), ...imageFields }, { additionalProperties: false });
export const proposeImageTool = {
  name: "propose_image",
  description:
    "Propose inserting a workspace PNG, JPEG, GIF, or SVG. path is relative to the document workspace or absolute within it. Maximum 20 MiB. frame is a box in points that the image fits in proportionally: mode contain (default) centers the whole image in it, and cover crops the image to fill it. Without frame, the image is centered and scaled to fit 70% of the slide's width and height. crop selects a region in original pixels. To give the image other proportions, pass both width and height to updateContent for the placed image. Supply proposalId to revise a pending proposal. Files are saved on approval.",
  inputSchema: publicSchema(ProposeImageInput),
};

export function imageProposalInput(value: unknown): ImageProposalInput {
  return checkInput(ImageProposal, value, "Supply baseVersion, slideId, path, and valid image insertion options.");
}

export function imageProposalFrame(deck: Deck, image: Pick<ImageAsset, "pixelWidth" | "pixelHeight">, frame?: ImageProposalInput["frame"]) {
  if (frame) return createFrame(points(frame.x), points(frame.y), Math.max(1, points(frame.width)), Math.max(1, points(frame.height)));
  const scale = Math.min((deck.slideSize.cx * 0.7) / image.pixelWidth, (deck.slideSize.cy * 0.7) / image.pixelHeight);
  const width = Math.max(1, Math.round(image.pixelWidth * scale)),
    height = Math.max(1, Math.round(image.pixelHeight * scale));
  return createFrame(Math.round((deck.slideSize.cx - width) / 2), Math.round((deck.slideSize.cy - height) / 2), width, height);
}

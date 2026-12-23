// The input of insert_image, which is both its published definition and the check at run time, and the default
// placement of the image. It reads no files, so every host shares it, including the headless page of the evaluation.
import { type Deck, EMU_PER_POINT, type ImageAsset } from "@ptica/core/app-api";
import { type Static, Type } from "typebox";

// The limits of edit_deck, so that an error names the fields of this tool.
const Id = Type.String({ minLength: 1, maxLength: 128, pattern: "^[A-Za-z0-9._:-]+$" });
const imageFields = {
  baseVersion: Type.Integer({ minimum: 0, description: "Version of the deck that you read, or that a later result gave" }),
  slideId: Id,
  path: Type.String({ minLength: 1, pattern: "\\S" }),
  id: Type.Optional(Id),
  title: Type.String({ minLength: 1, pattern: "\\S", description: "What the change does, in a few words, for the user" }),
  request: Type.Optional(Type.String()),
  summary: Type.Optional(Type.String()),
  changeId: Type.Optional({ ...Id, description: "The change that this adds to, as in edit_deck" }),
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
        width: Type.Number({ minimum: 0.01, maximum: 4032 }),
        height: Type.Number({ minimum: 0.01, maximum: 4032 }),
      },
      {
        additionalProperties: false,
        description:
          "Box in points for the image. The image keeps its proportions, so with contain it is centered in the box and may be smaller in one direction.",
      },
    ),
  ),
};
export const InsertImageInput = Type.Object({ document: Type.String(), ...imageFields }, { additionalProperties: false });
export type InsertImage = Static<typeof InsertImageInput>;
/**
 * The box in points that the image fits in: the frame that the agent gave, or a box centered on the slide that fits the
 * image in 70% of the slide's width and height.
 */
export function imageRect(
  deck: Deck,
  image: Pick<ImageAsset, "pixelWidth" | "pixelHeight">,
  frame?: InsertImage["frame"],
): { x: number; y: number; width: number; height: number } {
  if (frame) return { x: frame.x, y: frame.y, width: frame.width, height: frame.height };
  const scale = Math.min((deck.slideSize.cx * 0.7) / image.pixelWidth, (deck.slideSize.cy * 0.7) / image.pixelHeight);
  const width = Math.max(1, Math.round(image.pixelWidth * scale)),
    height = Math.max(1, Math.round(image.pixelHeight * scale));
  const x = Math.round((deck.slideSize.cx - width) / 2),
    y = Math.round((deck.slideSize.cy - height) / 2);
  return { x: x / EMU_PER_POINT, y: y / EMU_PER_POINT, width: width / EMU_PER_POINT, height: height / EMU_PER_POINT };
}

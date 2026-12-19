import {
  type CustomElement,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createTextBody,
  createTextBox,
  createTextRun,
  type Frame,
  points,
  type Rect,
  setPlainText,
} from "@ptica/core";
import { defineCommand, defineCustomElement, ExtensionRegistry, findCustomElement } from "@ptica/core/app-api";
import Type, { type Static } from "typebox";

export const TEXT_CARD_ID = "example:text-card";
/** 挿入時の既定の大きさ（pt）。作成の縦横比にも使う。 */
const TEXT_CARD_SIZE = { width: 320, height: 180 };
const Data = Type.Object({ color: Type.String({ pattern: "^[0-9A-F]{6}$" }) }, { additionalProperties: false });
/** The data of a text card: its background color as six uppercase hexadecimal digits. */
export type TextCardData = Static<typeof Data>;

/** WebとPPTXは同じ枠を使う。座標は独自要素の左上からのEMU。 */
export function textCardRects(element: Pick<CustomElement, "frame">): Record<string, Rect> {
  const inset = Math.min(points(12), element.frame.cx / 4, element.frame.cy / 4);
  const titleHeight = Math.max(0, Math.round(element.frame.cy / 3 - inset));
  return {
    title: { x: Math.round(inset), y: Math.round(inset), cx: Math.max(0, Math.round(element.frame.cx - 2 * inset)), cy: titleHeight },
    body: {
      x: Math.round(inset),
      y: Math.round(element.frame.cy / 3),
      cx: Math.max(0, Math.round(element.frame.cx - 2 * inset)),
      cy: Math.max(0, Math.round((element.frame.cy * 2) / 3 - inset)),
    },
  };
}
export function createTextCard(id: string, frame: Frame, title = "見出し", body = "本文"): CustomElement<TextCardData> {
  const text = (value: string, size: number) =>
    createTextBody(
      value
        .split(/\r\n?|\n/)
        .map((line) => createParagraph(line ? [createTextRun(line, { size })] : [], { endStyle: createTextRun("", { size }).style })),
    );
  return {
    type: "custom",
    id,
    name: "本文カード",
    description: "Example extension with named text slots",
    role: "none",
    frame,
    extension: TEXT_CARD_ID,
    dataVersion: 1,
    data: { color: "E8F0FF" },
    references: { assets: {}, elements: {} },
    textSlots: { title: text(title, 2400), body: text(body, 1800) },
  };
}
const textCardElement = defineCustomElement({
  id: TEXT_CARD_ID,
  version: 1,
  schema: Data,
  create: {
    description: "Card with directly editable title and body. Supply { title, body }.",
    schema: Type.Object({ title: Type.String(), body: Type.String() }, { additionalProperties: false }),
    aspectRatio: TEXT_CARD_SIZE.width / TEXT_CARD_SIZE.height,
    build({ title, body }, { frame }) {
      const { data, name, description, textSlots, references } = createTextCard("card", frame, title, body);
      return { data, name, description, references, ...(textSlots ? { textSlots } : {}) };
    },
  },
  toNative(element, { allocateId }) {
    const frame = element.frame;
    const rects = textCardRects(element);
    const children = [
      createShape(
        allocateId(`${element.id}.background`),
        "rect",
        { ...frame, rot: 0, flipH: false, flipV: false },
        { fill: { kind: "solid", color: { kind: "rgb", value: element.data.color } } },
      ),
    ];
    for (const [name, body] of Object.entries(element.textSlots ?? {})) {
      const rect = rects[name];
      if (!rect) throw new Error(`Unsupported text slot: ${name}`);
      children.push(
        createTextBox(allocateId(`${element.id}.${name}`), createFrame(frame.x + rect.x, frame.y + rect.y, rect.cx, rect.cy), body),
      );
    }
    const group = createGroup(element.id, children);
    group.frame = { ...frame };
    group.name = element.name;
    return [group];
  },
});
export function createTextCardExtensions(): ExtensionRegistry {
  return new ExtensionRegistry({
    elements: [textCardElement],
    commands: [
      defineCommand({
        name: "example.textCard.insert",
        description: "Add a card with directly editable title and body.",
        schema: Type.Object(
          { slideId: Type.String(), id: Type.String(), title: Type.String(), body: Type.String() },
          { additionalProperties: false },
        ),
        execute(deck, input) {
          const slide = deck.slides.find((slide) => slide.id === input.slideId);
          if (!slide) throw new Error("Target slide not found.");
          return [
            {
              type: "insertElement",
              slideId: slide.id,
              parentId: null,
              index: slide.elements.length,
              element: createTextCard(
                input.id,
                createFrame(points(80), points(80), points(TEXT_CARD_SIZE.width), points(TEXT_CARD_SIZE.height)),
                input.title,
                input.body,
              ),
            },
          ];
        },
      }),
      defineCommand({
        name: "example.textCard.title",
        description: "Update the card title using the shared text operations.",
        schema: Type.Object({ elementId: Type.String(), text: Type.String() }, { additionalProperties: false }),
        execute(deck, { elementId, text }) {
          if (!findCustomElement(deck, elementId, textCardElement)) throw new Error("Text card not found.");
          return setPlainText(deck, elementId, text, undefined, "title");
        },
      }),
    ],
  });
}

/**
 * The text card extension for createSlideSdk, without rendering. A host that renders slides passes createRenderSdk of
 * @ptica/sdk/render the extension with the renderers of @ptica/example-text-card/renderer:
 * { ...textCardExtension, renderers: createTextCardRenderers() }.
 */
export const textCardExtension = { id: TEXT_CARD_ID, model: createTextCardExtensions() };

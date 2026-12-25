// @vitest-environment happy-dom
import {
  type Bullet,
  createEmptyDeck,
  createParagraph,
  createTextStyle,
  type ImageAsset,
  type Paragraph,
} from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { bulletFields } from "./bullet-properties.ts";
import { paintOf } from "./color-field.ts";
import { redrawControls } from "./control-places.ts";
import { EDITOR_ROOT } from "./property-edit.ts";

/** The fields of a paragraph with the choices of its bullets open. A change draws the fields again, as in the panel. */
function editor(paragraph: Paragraph, images: readonly ImageAsset[] = []) {
  document.body.replaceChildren();
  const root = document.createElement("div");
  root.setAttribute(EDITOR_ROOT, "");
  const panel = document.createElement("div");
  root.append(panel);
  document.body.append(root);
  const state = { paragraph };
  const importImage = vi.fn();
  const draw = () =>
    redrawControls(panel, () => {
      panel.replaceChildren();
      bulletFields(
        panel,
        {
          format: () => ({ paragraph: state.paragraph, style: createTextStyle() }),
          mixed: new Set(),
          theme: createEmptyDeck().theme,
          apply: (_style, props) => {
            state.paragraph = { ...state.paragraph, ...props };
            draw();
          },
        },
        { images, imageUrl: ({ id }) => `blob:${id}`, importImage, changeLevel: vi.fn() },
      );
    });
  draw();
  const popover = () => root.querySelector<HTMLElement>(".pg-fields-popover")!;
  const field = <T extends HTMLElement = HTMLInputElement>(label: string) => popover().querySelector<T>(`[aria-label="${label}"]`)!;
  panel.querySelector<HTMLElement>('[aria-label="記号の種類・色・開始番号"]')!.click();
  return {
    state,
    popover,
    field,
    importImage,
    press: (label: string) => field(label).click(),
    change(label: string, value: string) {
      field(label).value = value;
      field(label).dispatchEvent(new Event("input", { bubbles: true }));
      field(label).dispatchEvent(new Event("change", { bubbles: true }));
    },
    checked: () => [...popover().querySelectorAll('.pg-mark-grid [aria-checked="true"]')].map((cell) => cell.getAttribute("aria-label")),
  };
}
const char = (props: Partial<Extract<Bullet, { kind: "char" }>>): Bullet => ({ kind: "char", char: "•", size: 100000, ...props });
/** Chooses to have no color of its own, in the color popover of the editor. */
const colorOfText = (input: HTMLInputElement) => paintOf(input)!.choose("none");

it("gives a number the color and the font of the text again, and leaves the text alone", () => {
  const { state, field, change, press } = editor(
    createParagraph([], {
      bullet: {
        kind: "number",
        scheme: "arabicPeriod",
        startAt: 1,
        color: { kind: "rgb", value: "FF0000" },
        font: { kind: "name", value: "Arial" },
      },
    }),
  );
  colorOfText(field("箇条書きの色"));
  change("箇条書きのフォント", "");
  expect(state.paragraph.bullet).toEqual({ kind: "number", scheme: "arabicPeriod", startAt: 1 });
  expect(field("箇条書きの色").closest(".pg-color")!.textContent).toBe("本文と同じ");
  change("始めの番号", "8");
  expect(state.paragraph.bullet).toMatchObject({ startAt: 8, restart: true });
  press("前の番号から続ける");
  expect(state.paragraph.bullet).toMatchObject({ restart: false });
  expect(state.paragraph.inlines).toEqual([]);
});

it("takes the size of a mark in % of the text or in pt, by what is typed after the number", () => {
  const { state, field, change } = editor(createParagraph([], { bullet: char({ size: 75000 }) }));
  expect(field("箇条書きの大きさ").value).toBe("75");
  change("箇条書きの大きさ", "18 pt");
  expect(state.paragraph.bullet).toEqual(char({ size: 75000, sizePoints: 1800 }));
  // A number alone keeps the unit that holds.
  change("箇条書きの大きさ", "20");
  expect(state.paragraph.bullet).toMatchObject({ sizePoints: 2000 });
  change("箇条書きの大きさ", "120%");
  expect(state.paragraph.bullet).toEqual(char({ size: 120000 }));
});

it("offers the large dot, and keeps the size and the place of the text with it", () => {
  const { state, press, checked } = editor(createParagraph([], { bullet: char({ size: 125000 }), marginLeft: 400000, indent: -200000 }));
  expect(checked()).toEqual(["•"]);
  press("●");
  expect(state.paragraph).toMatchObject({
    bullet: { kind: "char", char: "l", font: { kind: "name", value: "Wingdings" }, size: 125000 },
    marginLeft: 400000,
    indent: -200000,
  });
  expect(checked()).toEqual(["●"]);
});

it.each([
  ["another mark", "•", ({ press }: ReturnType<typeof editor>) => press("•")],
  ["a mark that is typed", "→", ({ change }: ReturnType<typeof editor>) => change("ほかの文字", "→")],
  ["the font of the text", "●", ({ change }: ReturnType<typeof editor>) => change("箇条書きのフォント", "")],
])("knows the large dot of PowerPoint, and %s leaves none of its code", (_, mark, choose) => {
  const own = { sizePoints: 1800, color: { kind: "rgb", value: "CC0000" } } as const;
  const shown = editor(createParagraph([], { bullet: char({ char: "\uf06c", font: { kind: "name", value: "Wingdings" }, ...own }) }));
  expect([shown.checked(), shown.field("ほかの文字").value]).toEqual([["●"], ""]);
  choose(shown);
  expect(shown.state.paragraph.bullet).toEqual(
    char({ char: mark, ...(mark === "•" && { font: { kind: "name", value: "Arial" } as const }), ...own }),
  );
});

it("does not turn a dot of Unicode into that of PowerPoint when something else changes", () => {
  const { state, change } = editor(createParagraph([], { bullet: char({ char: "●" }) }));
  change("箇条書きの大きさ", "150");
  expect(state.paragraph.bullet).toEqual(char({ char: "●", size: 150000 }));
});

it("draws the small dot in Arial, and drops the font with another mark", () => {
  const { state, press } = editor(createParagraph([], { bullet: char({ char: "●", size: 125000 }) }));
  press("•");
  expect(state.paragraph.bullet).toEqual(char({ size: 125000, font: { kind: "name", value: "Arial" } }));
  press("◆");
  expect(state.paragraph.bullet).toEqual(char({ char: "◆", size: 125000 }));
});

it("takes a mark of one or two characters that is typed, and follows a font of the theme", () => {
  const { state, field, change } = editor(createParagraph([], { bullet: char({}) }));
  change("ほかの文字", "→→→");
  expect(state.paragraph.bullet).toEqual(char({}));
  expect(field("ほかの文字").validationMessage).toBe("2文字までにしてください");
  change("ほかの文字", "→");
  change("箇条書きのフォント", "+major");
  expect(state.paragraph.bullet).toEqual(char({ char: "→", font: { kind: "theme", value: "major" } }));
});

it("shows the choices of one kind, also of a paragraph without a bullet, which gets one with the first choice", () => {
  const { state, field, press, popover } = editor(createParagraph([]));
  expect(field("ほかの文字")).not.toBeNull();
  expect(field("箇条書きの大きさ")).toBeNull();
  press("番号");
  expect(state.paragraph.bullet).toMatchObject({ kind: "number", scheme: "arabicPeriod" });
  expect(field("ほかの文字")).toBeNull();
  press("①");
  expect(state.paragraph.bullet).toMatchObject({ scheme: "circleNumDbPlain", startAt: 1 });
  expect(popover().contains(document.activeElement)).toBe(true);
});

it("shows the images of the document, and changes the bullet only once one of them is chosen", () => {
  const image = (id: string): ImageAsset => ({
    id,
    kind: "image",
    uri: `asset:${id}`,
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  });
  const bullet = char({});
  const { state, field, press, checked, importImage } = editor(createParagraph([], { bullet }), [image("one"), image("two")]);
  press("画像");
  expect(state.paragraph.bullet).toEqual(bullet);
  expect(field("箇条書きの大きさ")).toBeNull();
  [...field("箇条書きの画像").closest(".pg-popover")!.querySelectorAll("button")].find((own) => own.textContent === "画像を選ぶ")!.click();
  expect(importImage).toHaveBeenCalledOnce();
  press("画像 2");
  expect(state.paragraph.bullet).toEqual({ kind: "image", assetId: "two", size: 100000 });
  expect(checked()).toEqual(["画像 2"]);
  press("記号");
  expect(state.paragraph.bullet).toMatchObject({ kind: "char", char: "•" });
});

// @vitest-environment happy-dom
import { type Bullet, createEmptyDeck, createParagraph, createTextStyle, type Paragraph } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { bulletFields } from "./bullet-properties.ts";

/** The fields of a paragraph, which are drawn again after each change. */
function editor(paragraph: Paragraph) {
  const root = document.createElement("div");
  const state = { paragraph };
  const draw = () => {
    root.replaceChildren();
    bulletFields(root, {
      format: () => ({ paragraph: state.paragraph, style: createTextStyle() }),
      mixed: new Set(),
      theme: createEmptyDeck().theme,
      apply: (_style, props) => {
        state.paragraph = { ...state.paragraph, ...props };
      },
    });
  };
  draw();
  const field = (label: string) => root.querySelector<HTMLInputElement>(`[aria-label="${label}"]`)!;
  return {
    state,
    field,
    change(label: string, value: string) {
      field(label).value = value;
      field(label).dispatchEvent(new Event("change", { bubbles: true }));
      draw();
    },
  };
}
const char = (props: Partial<Extract<Bullet, { kind: "char" }>>): Bullet => ({ kind: "char", char: "•", size: 100000, ...props });

it("gives a number the color and the font of the text again, and leaves the text alone", () => {
  const { state, change } = editor(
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
  change("記号・番号の色", "text");
  change("記号・番号のフォント", "text");
  expect(state.paragraph.bullet).toEqual({ kind: "number", scheme: "arabicPeriod", startAt: 1 });
  change("開始番号", "8");
  expect(state.paragraph.bullet).toMatchObject({ startAt: 8, restart: true });
  change("番号の継続", "false");
  expect(state.paragraph.bullet).toMatchObject({ restart: false });
  expect(state.paragraph.inlines).toEqual([]);
});

it("takes the size of a mark in % of the text or in pt, by what is typed after the number", () => {
  const { state, field, change } = editor(createParagraph([], { bullet: char({ size: 75000 }) }));
  expect(field("記号・番号の大きさ").value).toBe("75");
  change("記号・番号の大きさ", "18 pt");
  expect(state.paragraph.bullet).toEqual(char({ size: 75000, sizePoints: 1800 }));
  // A number alone keeps the unit that holds.
  change("記号・番号の大きさ", "20");
  expect(state.paragraph.bullet).toMatchObject({ sizePoints: 2000 });
  change("記号・番号の大きさ", "120%");
  expect(state.paragraph.bullet).toEqual(char({ size: 120000 }));
});

it("offers the large dot, and keeps the size and the place of the text with it", () => {
  const { state, field, change } = editor(createParagraph([], { bullet: char({ size: 125000 }), marginLeft: 400000, indent: -200000 }));
  const options = [...(field("記号の候補") as unknown as HTMLSelectElement).options];
  expect(options.find((option) => option.value === "●")!.textContent).toContain("大きい黒丸");
  change("記号の候補", "●");
  expect(state.paragraph).toMatchObject({
    bullet: { kind: "char", char: "l", font: { kind: "name", value: "Wingdings" }, size: 125000 },
    marginLeft: 400000,
    indent: -200000,
  });
});

it.each([
  ["記号の候補", "•", "•"],
  ["独自の記号", "◆", "◆"],
  ["記号・番号のフォント", "text", "●"],
])("knows the large dot of PowerPoint, and %s %s leaves none of its code", (label, value, mark) => {
  const own = { sizePoints: 1800, color: { kind: "rgb", value: "CC0000" } } as const;
  const { state, field, change } = editor(
    createParagraph([], { bullet: char({ char: "\uf06c", font: { kind: "name", value: "Wingdings" }, ...own }) }),
  );
  expect(field("記号の候補").value).toBe("●");
  change(label, value);
  expect(state.paragraph.bullet).toEqual(
    char({ char: mark, ...(value === "•" && { font: { kind: "name", value: "Arial" } as const }), ...own }),
  );
});

it("does not turn a dot of Unicode into that of PowerPoint when something else changes", () => {
  const { state, change } = editor(createParagraph([], { bullet: char({ char: "●" }) }));
  change("記号・番号の大きさ", "150");
  expect(state.paragraph.bullet).toEqual(char({ char: "●", size: 150000 }));
});

it("draws the small dot in Arial, and drops the font with another mark", () => {
  const { state, change } = editor(createParagraph([], { bullet: char({ char: "●", size: 125000 }) }));
  change("記号の候補", "•");
  expect(state.paragraph.bullet).toEqual(char({ size: 125000, font: { kind: "name", value: "Arial" } }));
  change("記号の候補", "◆");
  expect(state.paragraph.bullet).toEqual(char({ char: "◆", size: 125000 }));
});

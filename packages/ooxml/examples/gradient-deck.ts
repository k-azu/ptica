import { createEmptyDeck, createFrame, createShape, createSlide, createTable, type Fill } from "@ptica/extension-office/model";

export function gradientDeck() {
  const deck = createEmptyDeck();
  const fill: Fill = {
    kind: "gradient",
    angle: 2700000,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1" } },
      { position: 35000, color: { kind: "rgb", value: "FF8800", alpha: 60000 } },
      { position: 100000, color: { kind: "theme", value: "accent2", transforms: [{ kind: "tint", value: 50000 }] } },
    ],
  };
  const shapes = (["rect", "ellipse", "rightArrow", "cube"] as const).map((geometry, i) =>
    createShape(`gradient-${i}`, geometry, createFrame(300000 + i * 2900000, 1000000, 2500000, 1500000), {
      fill: { ...fill, angle: i * 2700000, scaled: i % 2 === 0 },
      line: { kind: "none" },
    }),
  );
  shapes[2]!.frame.rot = 1800000;
  shapes[2]!.frame.flipH = true;
  const table = createTable("table", createFrame(300000, 3200000, 8000000, 2000000), 2, 2);
  table.cells[0]!.fill = fill;
  const slide = createSlide("gradients", [...shapes, table]);
  slide.background = {
    ...fill,
    angle: 5400000,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FFFFFF" } },
      { position: 100000, color: { kind: "rgb", value: "DDDDDD" } },
    ],
  };
  deck.slides.push(slide);
  return deck;
}

export const deck = gradientDeck();

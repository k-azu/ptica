import { isLineGeometry } from "../../packages/core/src/index.ts";
// 標準図形と濃淡の PowerPoint desktop 比較用資料。

import { SHAPE_CATALOG } from "../../packages/editor-ui/src/shape-gallery.ts";
import {
  type Color,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "../../packages/extension-office/src/model.ts";
export const deck = createEmptyDeck();
export const images = {};
const line = {
  kind: "solid",
  color: { kind: "theme", value: "accent1" },
  width: 12700,
  dash: "solid",
  headEnd: { type: "none", width: "med", length: "med" },
  tailEnd: { type: "none", width: "med", length: "med" },
} as const;
for (let start = 0; start < SHAPE_CATALOG.length; start += 24) {
  const slide = createSlide(`shapes-${start}`);
  for (const [i, item] of SHAPE_CATALOG.slice(start, start + 24).entries()) {
    const x = 24 + (i % 6) * 155,
      y = 24 + Math.floor(i / 6) * 125;
    slide.elements.push(
      createShape(item.geometry, item.geometry, createFrame(points(x + 20), points(y + 10), points(110), points(70)), {
        line,
        fill: isLineGeometry(item.geometry)
          ? { kind: "none" }
          : {
              kind: "solid",
              color: {
                kind: "theme",
                value: "accent1",
                transforms: [
                  { kind: "lumMod", value: 60000 },
                  { kind: "lumOff", value: 40000 },
                ],
              },
            },
      }),
    );
    slide.elements.push(
      createTextBox(
        `${item.geometry}-label`,
        createFrame(points(x), points(y + 90), points(150), points(30)),
        createTextBody([createParagraph([createTextRun(item.label, { size: 1000 })])], {
          insets: { left: 0, right: 0, top: 0, bottom: 0 },
        }),
      ),
    );
  }
  deck.slides.push(slide);
}
const colors = createSlide("tones");
for (const [col, value] of (
  ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"] as const
).entries()) {
  for (const [row, amount] of [0, 80000, 60000, 40000, -25000, -50000].entries()) {
    const color: Color = {
      kind: "theme",
      value,
      ...(amount
        ? {
            transforms:
              amount > 0
                ? [
                    { kind: "lumMod", value: 100000 - amount },
                    { kind: "lumOff", value: amount },
                  ]
                : [{ kind: "lumMod", value: 100000 + amount }],
          }
        : {}),
    };
    colors.elements.push(
      createShape(`tone-${row}-${col}`, "rect", createFrame(points(24 + col * 92), points(24 + row * 80), points(80), points(68)), {
        fill: { kind: "solid", color },
        line,
      }),
    );
  }
}
deck.slides.push(colors);

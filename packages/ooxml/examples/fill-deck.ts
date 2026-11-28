import {
  type Color,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  createTable,
  type Fill,
  PATTERN_PRESETS,
} from "@ptica/extension-office/model";

/** 色変換・焦点から広がるグラデーション・柄の塗りを、図形・背景・セルに使う資料。 */
export function fillDeck() {
  const deck = createEmptyDeck();
  const transformed: Color[] = [
    { kind: "theme", value: "accent1", transforms: [{ kind: "hueOff", value: 3600000 }] },
    { kind: "theme", value: "accent2", transforms: [{ kind: "comp", value: 0 }] },
    { kind: "theme", value: "dk2", transforms: [{ kind: "inv", value: 0 }] },
    { kind: "theme", value: "accent3", transforms: [{ kind: "gray", value: 0 }] },
    {
      kind: "theme",
      value: "accent4",
      transforms: [
        { kind: "gamma", value: 0 },
        { kind: "invGamma", value: 0 },
      ],
    },
    {
      kind: "theme",
      value: "accent5",
      transforms: [
        { kind: "redMod", value: 50000 },
        { kind: "greenOff", value: 20000 },
        { kind: "blue", value: 100000 },
      ],
    },
    {
      kind: "theme",
      value: "accent6",
      transforms: [
        { kind: "hue", value: 7200000 },
        { kind: "hueMod", value: 50000 },
      ],
    },
  ];
  const colors = transformed.map((color, i) =>
    createShape(`color-${i}`, "rect", createFrame(300000 + i * 1600000, 300000, 1400000, 900000), {
      fill: { kind: "solid", color },
      line: { kind: "none" },
    }),
  );
  const path = (kind: "circle" | "rect" | "shape", focus: [number, number, number, number]): Fill => ({
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FFFFFF" } },
      { position: 100000, color: { kind: "theme", value: "accent1", transforms: [{ kind: "lumMod", value: 75000 }] } },
    ],
    path: { kind, focus: { left: focus[0], top: focus[1], right: focus[2], bottom: focus[3] } },
  });
  const gradients = (
    [
      ["circle", [50000, 50000, 50000, 50000]],
      ["circle", [0, 0, 100000, 100000]],
      ["rect", [50000, 50000, 50000, 50000]],
      ["shape", [50000, 50000, 50000, 50000]],
    ] as const
  ).map(([kind, focus], i) =>
    createShape(`path-${i}`, i === 3 ? "star5" : "ellipse", createFrame(300000 + i * 2900000, 1500000, 2500000, 1500000), {
      fill: path(kind, [...focus]),
      line: { kind: "none" },
    }),
  );
  const patterns = PATTERN_PRESETS.map((preset, i) =>
    createShape(
      `pattern-${preset}`,
      "rect",
      createFrame(300000 + (i % 18) * 640000, 3300000 + Math.floor(i / 18) * 640000, 560000, 560000),
      {
        fill: { kind: "pattern", preset, foreground: { kind: "theme", value: "accent1" }, background: { kind: "rgb", value: "FFFFFF" } },
        line: { kind: "none" },
      },
    ),
  );
  const table = createTable("table", createFrame(300000, 5400000, 6000000, 800000), 1, 2);
  table.cells[0]!.fill = path("circle", [50000, 50000, 50000, 50000]);
  table.cells[1]!.fill = {
    kind: "pattern",
    preset: "smCheck",
    foreground: { kind: "rgb", value: "C00000" },
    background: { kind: "theme", value: "lt2" },
  };
  const slide = createSlide("fills", [...colors, ...gradients, ...patterns, table]);
  slide.background = {
    kind: "pattern",
    preset: "ltUpDiag",
    foreground: { kind: "rgb", value: "EEEEEE" },
    background: { kind: "rgb", value: "FFFFFF" },
  };
  deck.slides.push(slide);
  return deck;
}

export const deck = fillDeck();

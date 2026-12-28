// Windows版PowerPointのある環境で pnpm visual powerpoint tests/visual/gradients-deck.ts out/visual-desktop/gradients
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Fill,
} from "@ptica/extension-office/model";

type Gradient = Extract<Fill, { kind: "gradient" }>;
const frame = (x: number, y: number, w: number, h: number) => createFrame(x * 9525, y * 9525, w * 9525, h * 9525);
function fill(kind: "circle" | "rect" | "shape", focus = [50000, 50000, 50000, 50000], alpha = 100000): Gradient {
  return {
    kind: "gradient",
    angle: 0,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000", alpha } },
      { position: 50000, color: { kind: "rgb", value: "00FF00", alpha } },
      { position: 100000, color: { kind: "rgb", value: "0000FF", alpha } },
    ],
    path: { kind, focus: { left: focus[0]!, top: focus[1]!, right: focus[2]!, bottom: focus[3]! } },
  };
}
export const deck = createEmptyDeck();
// 行はcircle・rect・shape、列は矩形・菱形・星形。文字やフォントの差を混ぜず塗りだけを比較する。
deck.slides.push(
  createSlide(
    "gradient-kinds",
    (["circle", "rect", "shape"] as const).flatMap((kind, row) =>
      (["rect", "diamond", "star5"] as const).map((geometry, column) =>
        createShape(`${kind}-${geometry}`, geometry, frame(40 + column * 410, 40 + row * 220, 360, 160), {
          fill: fill(kind),
          line: { kind: "none" },
        }),
      ),
    ),
  ),
);
const focuses = [
  [0, 0, 100000, 100000],
  [100000, 0, 0, 100000],
  [0, 100000, 100000, 0],
  [100000, 100000, 0, 0],
  [25000, 25000, 25000, 25000],
  [50000, 20000, 50000, 20000],
  [20000, 50000, 20000, 50000],
  [0, 0, 0, 0],
];
deck.slides.push(
  createSlide(
    "gradient-focus",
    focuses.map((focus, i) =>
      createShape(`focus-${i}`, "rect", frame(40 + (i % 4) * 310, 80 + Math.floor(i / 4) * 320, 270, 220), {
        fill: fill("rect", focus, 50000),
        line: { kind: "none" },
      }),
    ),
  ),
);
const table = createTable("gradient-table", frame(100, 150, 1080, 240), 1, 3);
for (const [i, cell] of table.cells.entries()) {
  cell.fill = fill(i === 0 ? "circle" : i === 1 ? "rect" : "shape");
  cell.text = createTextBody([
    createParagraph([
      createTextRun(String(i + 1), {
        fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "name", value: "Arial" } },
        size: 1200,
      }),
    ]),
  ]);
}
const surfaces = createSlide("gradient-surfaces", [table]);
surfaces.background = fill("rect", [25000, 25000, 25000, 25000], 25000);
deck.slides.push(surfaces);
export const images = {};

// 以下は残る近似の比較用。実機の参照を得てから円形・曲線・特殊な色補間を詰める。
deck.slides.push(
  createSlide(
    "gradient-circle-focus",
    focuses.map((focus, i) =>
      createShape(`circle-focus-${i}`, "rect", frame(40 + (i % 4) * 310, 80 + Math.floor(i / 4) * 320, 270, 220), {
        fill: fill("circle", focus),
        line: { kind: "none" },
      }),
    ),
  ),
);
deck.slides.push(
  createSlide(
    "gradient-curves",
    [50000, 25000].flatMap((inset, row) =>
      (["roundRect", "ellipse", "donut", "cube"] as const).map((geometry, column) =>
        createShape(`curves-${row}-${geometry}`, geometry, frame(40 + column * 310, 80 + row * 320, 270, 220), {
          fill: fill("shape", [inset, inset, inset, inset], 50000),
          line: { kind: "none" },
        }),
      ),
    ),
  ),
);
const palettes: Gradient["stops"][] = [
  [
    { position: 0, color: { kind: "rgb", value: "FF0000" } },
    { position: 100000, color: { kind: "rgb", value: "0000FF" } },
  ],
  [
    { position: 0, color: { kind: "rgb", value: "000000" } },
    { position: 50000, color: { kind: "rgb", value: "FFFF00" } },
    { position: 100000, color: { kind: "rgb", value: "000000" } },
  ],
  [
    { position: 0, color: { kind: "rgb", value: "FF0000", alpha: 0 } },
    { position: 50000, color: { kind: "rgb", value: "00FF00", alpha: 50000 } },
    { position: 100000, color: { kind: "rgb", value: "0000FF", alpha: 100000 } },
  ],
];
deck.slides.push(
  createSlide(
    "gradient-interpolation",
    palettes.flatMap((stops, row) =>
      (["linear", "circle", "rect"] as const).map((kind, column) => {
        const gradient = fill(kind === "linear" ? "rect" : kind);
        if (kind === "linear") delete gradient.path;
        gradient.stops = stops;
        return createShape(`interpolation-${row}-${kind}`, "rect", frame(40 + column * 410, 40 + row * 220, 360, 160), {
          fill: gradient,
          line: { kind: "none" },
        });
      }),
    ),
  ),
);
// The angle of a scaled gradient depends on the shape of the box. Two colors that share their channels blend along another curve
// than the channels of red and blue show.
const whiteToDark: Gradient["stops"] = [
  { position: 0, color: { kind: "rgb", value: "FFFFFF" } },
  { position: 100000, color: { kind: "rgb", value: "104862" } },
];
const { path: _path, ...linear } = fill("rect");
deck.slides.push(
  createSlide("gradient-scaled", [
    ...[30, 45, 100, 160, 225, 315].flatMap((degrees, i) =>
      [frame(40 + (i % 3) * 410, 40 + Math.floor(i / 3) * 110, 360, 90), frame(40 + i * 205, 280, 90, 200)].map((box, tall) =>
        createShape(`scaled-${degrees}-${tall ? "tall" : "wide"}`, "rect", box, {
          fill: { ...linear, angle: degrees * 60000 },
          line: { kind: "none" },
        }),
      ),
    ),
    ...([linear, fill("circle"), fill("rect")] as Gradient[]).map((gradient, i) =>
      createShape(`white-to-dark-${gradient.path?.kind ?? "linear"}`, "rect", frame(40 + i * 410, 500, 360, 180), {
        fill: { ...gradient, stops: whiteToDark },
        line: { kind: "none" },
      }),
    ),
  ]),
);

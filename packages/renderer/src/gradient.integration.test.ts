import { createEmptyDeck, createFrame, createShape, createSlide, type Fill, type PatternPreset } from "@ptica/extension-office/model";
import { Window } from "happy-dom";
import { expect, it } from "vitest";
import { gradientFillTile } from "./gradient-fill.ts";
import { pathGradientMarkup } from "./path-gradient.ts";
import { createSlideView, renderSlide } from "./render.ts";
import { cssFill, gradientDirection } from "./style.ts";

const fill: Extract<Fill, { kind: "gradient" }> = {
  kind: "gradient",
  angle: 0,
  scaled: true,
  stops: [
    { position: 100000, color: { kind: "rgb", value: "0000FF", alpha: 25000 } },
    { position: 0, color: { kind: "theme", value: "accent1" } },
  ],
};
const doc = new Window().document as unknown as Document;

it("基準矩形を図形の相対座標で置き、タイルの実寸から方向と焦点を計算する", () => {
  const gradient = { ...fill, tileRect: { left: -25000, top: 10000, right: -75000, bottom: -110000 }, flip: "xy" as const };
  const tile = gradientFillTile(gradient, createEmptyDeck().theme, 200, 100, "test");
  expect(tile).toMatchObject({ x: -50, y: 10, width: 800, height: 400 });
  expect(tile.svg).toContain('x1="0" y1="100" x2="400" y2="100"');
  expect(tile.svg).toContain("translate(800 400) scale(-1 -1)");
  const circle = gradientFillTile(
    { ...gradient, path: { kind: "circle", focus: { left: 100000, top: 100000, right: 0, bottom: 0 } } },
    createEmptyDeck().theme,
    200,
    100,
    "test",
  );
  expect(circle.svg).toContain(`cx="200" cy="100" fx="400" fy="200" r="${Math.hypot(200, 100)}"`);
  expect(cssFill(gradient, createEmptyDeck().theme, 200, 100)).toContain("-50px 10px / 800px 400px repeat");
  expect(cssFill(gradient, createEmptyDeck().theme, 200, 100)).toBe(cssFill(gradient, createEmptyDeck().theme, 200, 100));
});

it("退化した基準矩形の描画はNaNを作らず、保存値を変えない", () => {
  const gradient = { ...fill, tileRect: { left: 100000, top: 0, right: 0, bottom: 0 } };
  const before = structuredClone(gradient);
  const tile = gradientFillTile(gradient, createEmptyDeck().theme, 200, 100, "test");
  expect(tile).toMatchObject({ x: 0, y: 0, width: 200, height: 100 });
  expect(tile.svg).not.toMatch(/NaN|Infinity/);
  expect(gradient).toEqual(before);
});
function setup(patch: Partial<typeof fill> = {}) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(0, 0, 1905000, 952500), { fill: { ...fill, ...patch } })]));
  return deck;
}

it.each([
  [0, true, 0, 50, 200, 50],
  [5400000, true, 100, 0, 100, 100],
  [2700000, false, 25, -25, 175, 125],
  [2700000, true, 60, -30, 140, 130],
  [10800000, true, 200, 50, 0, 50],
])("draws an angle of %s with scaled=%s across a rectangle", (angle, scaled, ...expected) => {
  const deck = setup({ angle, scaled });
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  const gradient = root.querySelector("linearGradient")!;
  for (const [i, key] of ["x1", "y1", "x2", "y2"].entries()) expect(Number(gradient.getAttribute(key))).toBeCloseTo(expected[i]!, 8);
  expect(gradient.getAttribute("gradientUnits")).toBe("userSpaceOnUse");
  const stops = [...gradient.querySelectorAll("stop")];
  expect(stops[0]!.getAttribute("offset")).toBe("0");
  expect(stops.at(-1)!.getAttribute("offset")).toBe("1");
  expect(stops[0]!.getAttribute("stop-color")).toBe(`#${deck.theme.colors.accent1}`);
  expect(stops.at(-1)!.getAttribute("stop-opacity")).toBe("0.25");
  expect(root.querySelector("path")!.getAttribute("fill")).toBe(`url(#${gradient.id})`);
  expect((deck.slides[0]!.elements[0] as { fill: Fill }).fill).toEqual({ ...fill, angle, scaled });
});

it("同じ図形の複数表示でIDが衝突せず、塗り変更で古い定義を残さない", () => {
  const deck = setup();
  const a = createSlideView({ document: doc }),
    b = createSlideView({ document: doc });
  a.update(deck, deck.slides[0]!);
  b.update(deck, deck.slides[0]!);
  expect(a.element.querySelector("linearGradient")!.id).not.toBe(b.element.querySelector("linearGradient")!.id);
  const copy = structuredClone(deck);
  const shape = copy.slides[0]!.elements[0]!;
  if (shape.type === "shape") shape.fill = { kind: "none" };
  a.update(copy, copy.slides[0]!);
  expect(a.element.querySelector("linearGradient")).toBeNull();
  a.dispose();
  b.dispose();
});

it("背景と表セルにも同じ角度・位置・不透明度を使う", () => {
  const theme = createEmptyDeck().theme;
  theme.colors.accent1 = "4472C4";
  expect(cssFill(fill, theme, 200, 100)).toMatch(/^linear-gradient\(90deg, rgb\(68 114 196\) 0%,/);
  expect(cssFill(fill, theme, 200, 100)).toMatch(/rgb\(0 0 255 \/ 0.25\) 100%\)$/);
  expect(cssFill({ ...fill, angle: 2700000, scaled: false }, theme, 200, 100)).toContain("135deg");
});

it("縮小表示で1px未満になってもscaledの方向は変わらない", () => {
  const gradient = { ...fill, angle: 2700000 };
  const normal = gradientDirection(gradient, 200, 100);
  const small = gradientDirection(gradient, 0.2, 0.1);
  expect(small.x).toBeCloseTo(normal.x, 10);
  expect(small.y).toBeCloseTo(normal.y, 10);
});

it("立体図形の面ごとの濃淡を分岐点に反映し透明度を保持する", () => {
  const deck = setup();
  const shape = deck.slides[0]!.elements[0]!;
  if (shape.type === "shape") shape.geometry = "cube";
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  const gradients = [...root.querySelectorAll("linearGradient")];
  expect(gradients.length).toBeGreaterThan(1);
  expect(new Set(gradients.map((g) => g.querySelector("stop")!.getAttribute("stop-color"))).size).toBeGreaterThan(1);
  for (const gradient of gradients) expect([...gradient.querySelectorAll("stop")].at(-1)!.getAttribute("stop-opacity")).toBe("0.25");
});

it("円形の外接円を保ち、内側の焦点だけをfillToRectで動かす", () => {
  const deck = setup({ path: { kind: "circle", focus: { left: 0, top: 0, right: 100000, bottom: 100000 } } });
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  expect(root.querySelector("linearGradient")).toBeNull();
  const gradient = root.querySelector("radialGradient")!;
  expect([gradient.getAttribute("cx"), gradient.getAttribute("cy")]).toEqual(["100", "50"]);
  expect([gradient.getAttribute("fx"), gradient.getAttribute("fy")]).toEqual(["0", "0"]);
  expect(Number(gradient.getAttribute("r"))).toBeCloseTo(Math.hypot(100, 50), 8);
  expect(root.querySelector("path")!.getAttribute("fill")).toBe(`url(#${gradient.id})`);
  const background = cssFill((deck.slides[0]!.elements[0] as { fill: Fill }).fill, deck.theme, 200, 100);
  expect(decodeURIComponent(background.match(/data:image\/svg\+xml,([^" ]+)/)![1]!)).toContain('cx="100" cy="50" fx="0" fy="0"');
});

it("repeats a pattern of 8 x 8 pixels in a fixed size, also in backgrounds and cells", async () => {
  const { patternCells } = await import("./pattern.ts");
  const { PATTERN_PRESETS } = await import("@ptica/extension-office/model");
  const deck = createEmptyDeck();
  const pattern: Fill = {
    kind: "pattern",
    preset: "narHorz",
    foreground: { kind: "rgb", value: "FF0000" },
    background: { kind: "theme", value: "lt1" },
  };
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(0, 0, 1905000, 952500), { fill: pattern })]));
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  const element = root.querySelector("pattern")!;
  expect(element.getAttribute("patternUnits")).toBe("userSpaceOnUse");
  expect(element.querySelectorAll("g > rect")).toHaveLength(32);
  expect(element.querySelector("rect")!.getAttribute("fill")).toBe("rgb(255 255 255)");
  expect(root.querySelector("path")!.getAttribute("fill")).toBe(`url(#${element.id})`);
  expect(cssFill(pattern, deck.theme, 100, 100, 2)).toMatch(/^url\("data:image\/svg\+xml,.*"\) 0 0 \/ 16px 16px repeat$/);
  // A picture of the bitmap, as PowerPoint draws it. A dot is a pixel that a smoothed line covers in part.
  const picture = (preset: PatternPreset) => {
    const rows = Array.from({ length: 8 }, () => Array<string>(8).fill(" "));
    for (const { x, y, opacity } of patternCells(preset)) rows[y]![x] = opacity === 1 ? "#" : ".";
    return rows.map((row) => row.join("").trimEnd());
  };
  expect(picture("pct20")).toEqual(["#   #", "", "  #   #", "", "#   #", "", "  #   #", ""]);
  expect(picture("solidDmnd")).toEqual(["   #", "  ###", " #####", "#######", " #####", "  ###", "   #", ""]);
  expect(picture("dnDiag")).toEqual(["#.     .", ".#.", " .#.", "  .#.", "   .#.", "    .#.", "     .#.", ".     .#"]);
  for (const preset of PATTERN_PRESETS) {
    const count = patternCells(preset).length;
    expect(count, preset).toBeGreaterThan(0);
    expect(count, preset).toBeLessThan(64);
  }
});

it.each(["rect", "shape"] as const)("%s型は円形に置き換えず、焦点と外周を結ぶ", (kind) => {
  const deck = setup({ path: { kind, focus: { left: 25000, top: 25000, right: 25000, bottom: 25000 } } });
  const original = structuredClone(deck);
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  expect(root.querySelector("radialGradient")).toBeNull();
  const focusPoints = "50,25 150,25 150,75 50,75";
  expect(root.querySelector("pattern polygon")!.getAttribute("points")).toBe(focusPoints);
  const stops = [...root.querySelectorAll("stop")];
  expect(stops[0]!.getAttribute("offset")).toBe("0");
  expect(stops.at(-1)!.getAttribute("offset")).toBe("1");
  expect(stops[0]!.getAttribute("stop-color")).toBe(`#${deck.theme.colors.accent1}`);
  expect(stops.at(-1)!.getAttribute("stop-opacity")).toBe("0.25");
  const shapeFill = (deck.slides[0]!.elements[0] as { fill: Fill }).fill;
  const background = cssFill(shapeFill, deck.theme, 200, 100);
  expect(background).toMatch(/^url\("data:image\/svg\+xml,/);
  expect(decodeURIComponent(background.match(/data:image\/svg\+xml,([^" ]+)/)![1]!)).toContain(`points="${focusPoints}"`);
  expect(cssFill(shapeFill, deck.theme, 200, 100)).toBe(background);
  expect(deck).toEqual(original);
});

it("図形型は調整済みの輪郭を使い、複数表示の参照IDが衝突しない", () => {
  const deck = setup({ path: { kind: "shape", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } } });
  const shape = deck.slides[0]!.elements[0]!;
  if (shape.type === "shape") {
    shape.geometry = "star5";
    shape.adjustments = { adj: 30000 };
  }
  const a = createSlideView({ document: doc }),
    b = createSlideView({ document: doc });
  a.update(deck, deck.slides[0]!);
  b.update(deck, deck.slides[0]!);
  expect(a.element.querySelector("radialGradient")).toBeNull();
  expect(a.element.querySelectorAll("pattern polygon")).toHaveLength(11);
  const ids = [...a.element.querySelectorAll("[id]"), ...b.element.querySelectorAll("[id]")].map((el) => el.id);
  expect(new Set(ids).size).toBe(ids.length);
  const changed = structuredClone(deck);
  const next = changed.slides[0]!.elements[0]!;
  if (next.type === "shape") next.fill = { kind: "none" };
  a.update(changed, changed.slides[0]!);
  expect(a.element.querySelector("pattern")).toBeNull();
  a.dispose();
  b.dispose();
});

it.each(["roundRect", "ellipse", "cube"] as const)("%sの曲線・複数面も円形に置き換えず輪郭を結ぶ", (geometry) => {
  const deck = setup({ path: { kind: "shape", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } } });
  const shape = deck.slides[0]!.elements[0]!;
  if (shape.type === "shape") shape.geometry = geometry;
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  expect(root.querySelector("radialGradient")).toBeNull();
  expect(root.querySelector("pattern")).not.toBeNull();
});

it("穴のある輪郭は外接円の近似を保つ", () => {
  const deck = setup({ path: { kind: "shape", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } } });
  const shape = deck.slides[0]!.elements[0]!;
  if (shape.type === "shape") shape.geometry = "donut";
  expect(renderSlide(deck, deck.slides[0]!, { document: doc }).element.querySelector("radialGradient")).not.toBeNull();
});

it.each([
  [0, 0, 100000, 100000],
  [100000, 0, 0, 100000],
  [0, 100000, 100000, 0],
  [100000, 100000, 0, 0],
  [50000, 0, 50000, 0],
  [0, 50000, 0, 50000],
  [0, 0, 0, 0],
])("角・線・全面の焦点%s,%s,%s,%sで未定義の座標を作らない", (left, top, right, bottom) => {
  const deck = setup({ path: { kind: "rect", focus: { left, top, right, bottom } } });
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  expect(root.innerHTML).not.toMatch(/NaN|Infinity/);
  expect(root.querySelector("radialGradient")).toBeNull();
});

it("外部・反転した焦点は値を保持し、従来の放射状の近似へ戻す", () => {
  for (const focus of [
    { left: -25000, top: 50000, right: 125000, bottom: 50000 },
    { left: 75000, top: 50000, right: 75000, bottom: 50000 },
  ]) {
    const deck = setup({ path: { kind: "rect", focus } });
    const original = structuredClone(deck);
    const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
    expect(root.querySelector("radialGradient")).not.toBeNull();
    expect(deck).toEqual(original);
  }
});

it.each([
  { left: 0, top: 0, right: 100000, bottom: 100000 },
  { left: 0, top: 0, right: 50000, bottom: 50000 },
  { left: 50000, top: 0, right: 50000, bottom: 0 },
])("凹形状で塗りが折り返す焦点%jは値を保持して放射状の近似に戻す", (focus) => {
  const deck = setup({ path: { kind: "shape", focus } });
  const shape = deck.slides[0]!.elements[0]!;
  if (shape.type === "shape") shape.geometry = "star5";
  const original = structuredClone(deck);
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  expect(root.querySelector("pattern")).toBeNull();
  expect(root.querySelector("radialGradient")).not.toBeNull();
  expect(deck).toEqual(original);
});

it.each([
  ["M 100 0 L 200 50 L 100 100 L 0 50 Z", ["100,0 200,50 100,50", "200,50 100,100 100,50", "100,100 0,50 100,50", "0,50 100,0 100,50"]],
  ["M 0 50 L 100 100 L 200 50 L 100 0 Z", ["0,50 100,100 100,50", "100,100 200,50 100,50", "200,50 100,0 100,50", "100,0 0,50 100,50"]],
])("joins each outline edge to the inner focus whatever the vertex order: %s", (d, triangles) => {
  const theme = createEmptyDeck().theme;
  const gradient = {
    ...fill,
    path: { kind: "shape" as const, focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
  };
  const markup = pathGradientMarkup(gradient, theme, 200, 100, d) ?? "";
  expect(markup).toContain('<polygon points="100,50 100,50 100,50 100,50"');
  expect([...markup.matchAll(/<polygon points="([^"]+)" fill="url/g)].map((m) => m[1])).toEqual(triangles);
  gradient.path.focus = { left: 0, top: 0, right: 100000, bottom: 100000 };
  expect(pathGradientMarkup(gradient, theme, 200, 100, d)).toBeUndefined();
});

it.each([
  [25000, 25000, 25000, 25000, "50,25 150,25 150,75 50,75"],
  [50000, 20000, 50000, 20000, "100,20 100,20 100,80 100,80"],
  [20000, 50000, 20000, 50000, "40,50 160,50 160,50 40,50"],
  [0, 0, 0, 0, "0,0 200,0 200,100 0,100"],
] as const)("四角形型の線・面・全面の焦点%s,%s,%s,%sを内側の輪郭として保持する", (left, top, right, bottom, points) => {
  const deck = setup({ path: { kind: "rect", focus: { left, top, right, bottom } } });
  const original = structuredClone(deck);
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  expect(root.querySelector("pattern polygon")!.getAttribute("points")).toBe(points);
  expect(deck).toEqual(original);
});

import { createEmptyDeck, type Fill } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { gradientStops } from "./gradient-stops.ts";

const theme = createEmptyDeck().theme;
const stops: Extract<Fill, { kind: "gradient" }>["stops"] = [
  { position: 0, color: { kind: "rgb", value: "FF0000" } },
  { position: 100000, color: { kind: "rgb", value: "0000FF" } },
];

it("the middle of two colors is a light purple and not a dark one, as in PowerPoint", () => {
  const before = structuredClone(stops);
  expect(gradientStops(stops, theme).find((s) => s.position === 50000)?.color).toEqual({ kind: "rgb", value: "BA00BA" });
  expect(stops).toEqual(before);
});

// PowerPoint 16.0 draws EDEEF0, BAC0C4 and 6A7987 here, give or take 1.
it.each(["linear", "path"] as const)("mixes the light of two colors along the curve of PowerPoint (%s)", (kind) => {
  const pair = [
    { position: 0, color: { kind: "rgb" as const, value: "FFFFFF" } },
    { position: 100000, color: { kind: "rgb" as const, value: "104862" } },
  ];
  const at = (position: number) => gradientStops(pair, theme, kind).find((s) => s.position === position)?.color;
  expect([25000, 50000, 75000].map(at)).toEqual(["EDEEEF", "BABFC4", "6B7B88"].map((value) => ({ kind: "rgb", value })));
});

it("両端が同色の3色は中間停止点の左右で明るい成分を広げる", () => {
  const three = [stops[0]!, { ...stops[1]!, position: 50000 }, { ...stops[0]!, position: 100000 }];
  const result = gradientStops(three, theme);
  expect(result.find((s) => s.position === 25000)?.color).toEqual(result.find((s) => s.position === 75000)?.color);
  expect(result.find((s) => s.position === 50000)?.color).toEqual(stops[1]!.color);
  const path = gradientStops(three, theme, "path");
  expect(path.find((s) => s.position === 25000)?.color).toEqual({ kind: "rgb", value: "BC00BC" });
  expect(path.find((s) => s.position === 75000)?.color).toEqual({ kind: "rgb", value: "BC00BC" });
});

it("片端が99%・3色の両端が異なる場合は線形補間を保つ", () => {
  const inset = [stops[0]!, { ...stops[1]!, position: 99000 }];
  const three = [stops[0]!, { position: 50000, color: { kind: "rgb" as const, value: "00FF00" } }, stops[1]!];
  expect(gradientStops(inset, theme)).toEqual(inset);
  expect(gradientStops(three, theme)).toEqual(three);
});

it("resolves theme colors and changes the opacity evenly, apart from the colors", () => {
  theme.colors.accent1 = "FF0000";
  const result = gradientStops([{ ...stops[0]!, color: { kind: "theme", value: "accent1", alpha: 0 } }, stops[1]!], theme);
  expect(result.find((s) => s.position === 50000)?.color).toEqual({ kind: "rgb", value: "BA00BA", alpha: 50000 });
});

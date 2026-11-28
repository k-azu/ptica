import { createEmptyDeck, type Fill } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { gradientStops } from "./gradient-stops.ts";

const theme = createEmptyDeck().theme;
const stops: Extract<Fill, { kind: "gradient" }>["stops"] = [
  { position: 0, color: { kind: "rgb", value: "FF0000" } },
  { position: 100000, color: { kind: "rgb", value: "0000FF" } },
];

it("PowerPointの両端2色の中央は暗い紫ではなく明るい紫になる", () => {
  const before = structuredClone(stops);
  expect(gradientStops(stops, theme).find((s) => s.position === 50000)?.color).toEqual({ kind: "rgb", value: "B900B9" });
  expect(stops).toEqual(before);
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

it("テーマ色を解決し、透明度は色の補間と独立に線形で変える", () => {
  theme.colors.accent1 = "FF0000";
  const result = gradientStops([{ ...stops[0]!, color: { kind: "theme", value: "accent1", alpha: 0 } }, stops[1]!], theme);
  expect(result.find((s) => s.position === 50000)?.color).toEqual({ kind: "rgb", value: "B900B9", alpha: 50000 });
});

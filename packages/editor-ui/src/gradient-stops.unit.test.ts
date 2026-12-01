import { createEmptyDeck } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { type GradientStop, insertStop, moveStop, reverseStops, stopColorAt, stopsCss, widestGapCenter } from "./gradient-stops.ts";

const theme = createEmptyDeck().theme;
const rgb = (position: number, value: string, alpha?: number): GradientStop => ({
  position,
  color: { kind: "rgb", value, ...(alpha === undefined ? {} : { alpha }) },
});

it("分岐点の間の色をsRGBと不透明度で補間し、範囲の外は端の色を使う", () => {
  const stops = [rgb(20000, "000000", 0), rgb(60000, "FF0080")];
  expect(stopColorAt(stops, 40000, theme)).toEqual({ kind: "rgb", value: "800040", alpha: 50000 });
  expect(stopColorAt(stops, 0, theme)).toEqual(stops[0]!.color);
  expect(stopColorAt(stops, 90000, theme)).toEqual(stops[1]!.color);
  expect(stopColorAt(stops, 60000, theme)).toEqual(stops[1]!.color);
});

it("両端が同じテーマ色の区間では、追加した分岐点もテーマ参照を保つ", () => {
  const color = { kind: "theme", value: "accent1" } as const;
  const { stops, index } = insertStop(
    [
      { position: 0, color },
      { position: 100000, color },
    ],
    30000,
    theme,
  );
  expect(index).toBe(1);
  expect(stops[1]).toEqual({ position: 30000, color });
});

it("追加の既定の位置は最も広い区間の中央", () => {
  expect(widestGapCenter([rgb(0, "000000"), rgb(10000, "000000"), rgb(70000, "000000"), rgb(100000, "000000")])).toBe(40000);
});

it("移動すると位置順を保ち、対象の新しい番号を返す", () => {
  const stops = [rgb(0, "000000"), rgb(50000, "111111"), rgb(100000, "222222")];
  const moved = moveStop(stops, 0, 70000);
  expect(moved.index).toBe(1);
  expect(moved.stops.map((stop) => stop.color.value)).toEqual(["111111", "000000", "222222"]);
});

it("同じ位置の分岐点は、追い越すまで前後を入れ替えない", () => {
  const stops = [rgb(30000, "000000"), rgb(50000, "111111")];
  expect(moveStop(stops, 0, 50000).stops.map((stop) => stop.color.value)).toEqual(["000000", "111111"]);
  expect(moveStop(stops, 1, 30000).stops.map((stop) => stop.color.value)).toEqual(["000000", "111111"]);
  expect(moveStop(moveStop(stops, 0, 50000).stops, 0, 51000).stops.map((stop) => stop.color.value)).toEqual(["111111", "000000"]);
});

it("反転は位置を鏡映し、同じ位置の分岐点の前後も入れ替える", () => {
  const stops = [rgb(0, "000000"), rgb(40000, "111111"), rgb(40000, "222222"), rgb(100000, "333333")];
  expect(reverseStops(stops)).toEqual([rgb(0, "333333"), rgb(60000, "222222"), rgb(60000, "111111"), rgb(100000, "000000")]);
  expect(reverseStops(reverseStops(stops))).toEqual(stops);
});

it("帯のCSSは不透明度を色に含める", () => {
  expect(stopsCss([rgb(0, "000000", 50000), rgb(100000, "FFFFFF")], theme)).toBe("linear-gradient(90deg, #00000080 0%, #FFFFFFff 100%)");
});

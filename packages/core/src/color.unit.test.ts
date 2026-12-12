import { expect, it } from "vitest";
import { resolveColor, transformRgb } from "./color.ts";
import type { Color } from "./drawing-view.ts";
import { createEmptyDeck } from "./factory.ts";

it("濃淡は透明度に依存せず、テーマを変えると追従する", () => {
  const theme = createEmptyDeck().theme;
  theme.colors.accent1 = "FF0000";
  const color: Color = {
    kind: "theme",
    value: "accent1",
    alpha: 40000,
    transforms: [
      { kind: "lumMod", value: 50000 },
      { kind: "lumOff", value: 50000 },
    ],
  };
  expect(resolveColor(color, theme)).toBe("FF8080");
  expect(resolveColor(color, { ...theme, colors: { ...theme.colors, accent1: "0000FF" } })).toBe("8080FF");
  expect(color.value).toBe("accent1");
  expect(color.alpha).toBe(40000);
});
it("色変換は指定順に適用し、白や黒を経由しても色相を失わない", () => {
  expect(
    transformRgb("FF0000", [
      { kind: "lum", value: 100000 },
      { kind: "lum", value: 50000 },
    ]),
  ).toBe("FF0000");
  expect(
    transformRgb("404040", [
      { kind: "lumMod", value: 50000 },
      { kind: "lumOff", value: 25000 },
    ]),
  ).toBe("606060");
  expect(
    transformRgb("404040", [
      { kind: "lumOff", value: 25000 },
      { kind: "lumMod", value: 50000 },
    ]),
  ).toBe("404040");
});

it.each([
  ["FF0000", "BC8989"],
  ["00FF00", "89BC89"],
  ["0000FF", "8989BC"],
  ["000000", "898989"],
  ["FFFFFF", "BCBCBC"],
])("tint→shadeの光量の混合: %s → %s", (value, expected) => {
  expect(
    transformRgb(value, [
      { kind: "tint", value: 50000 },
      { kind: "shade", value: 50000 },
    ]),
  ).toBe(expected);
});
it("tintとshadeの順序・端点・透明度を維持する", () => {
  expect(
    transformRgb("FF0000", [
      { kind: "shade", value: 50000 },
      { kind: "tint", value: 50000 },
    ]),
  ).toBe("E1BCBC");
  for (const value of ["000000", "010204", "123456", "FFFFFF"]) {
    expect(
      transformRgb(value, [
        { kind: "tint", value: 100000 },
        { kind: "shade", value: 100000 },
      ]),
    ).toBe(value);
    expect(transformRgb(value, [{ kind: "shade", value: 0 }])).toBe("000000");
    expect(transformRgb(value, [{ kind: "tint", value: 0 }])).toBe("FFFFFF");
  }
  const theme = createEmptyDeck().theme;
  const color: Color = {
    kind: "theme",
    value: "accent1",
    alpha: 40000,
    transforms: [
      { kind: "tint", value: 50000 },
      { kind: "shade", value: 50000 },
    ],
  };
  expect(resolveColor(color, { ...theme, colors: { ...theme.colors, accent1: "FF0000" } })).toBe("BC8989");
  expect(color.alpha).toBe(40000);
});

import { Color as CoreColor, Theme as CoreTheme, createEmptyDeck, resolveColor as resolveCoreColor } from "@ptica/core/app-api";
import { Color, resolveColor, Theme } from "@ptica/drawingml";
import { expect, it } from "vitest";

it("既存のCoreとDrawingMLがテーマと色変換の定義を共有する", () => {
  const theme = createEmptyDeck().theme;
  theme.colors.accent1 = "AA5500";
  const color = { kind: "theme", value: "accent1", transforms: [{ kind: "shade", value: 50000 }] } as const;
  const input: Color = { ...color, transforms: [...color.transforms] };
  expect(CoreColor).toBe(Color);
  expect(CoreTheme).toBe(Theme);
  expect(resolveColor(input, theme)).toBe(resolveCoreColor(input, theme));
});

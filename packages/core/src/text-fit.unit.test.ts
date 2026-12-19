import { createParagraph, createTextBody, createTextRun, createTextStyle, resolvedTextBody } from "@ptica/core/engine";
import { expect, it } from "vitest";

it.each([
  [37281, 900],
  [52000, 1200],
  [52100, 1300],
  [69719, 1700],
])("縮小率%sの描画サイズをPowerPointと同じ整数ptへ解決する", (fontScale, expected) => {
  const body = createTextBody([createParagraph([createTextRun("本文", { size: 2400 })], { endStyle: createTextStyle({ size: 2400 }) })], {
    autofit: { kind: "shrinkText", fontScale },
  });
  const before = structuredClone(body),
    result = resolvedTextBody(body);
  expect(result.paragraphs[0]!.inlines[0]!.style.size).toBe(expected);
  expect(result.paragraphs[0]!.endStyle.size).toBe(expected);
  expect(body).toEqual(before);
  expect(resolvedTextBody(result)).toBe(result);
});

it("縮小しないときは小数ptの書式を丸めない", () => {
  const body = createTextBody([createParagraph([createTextRun("本文", { size: 1850 })])], {
    autofit: { kind: "shrinkText", fontScale: 100000, lineSpacingReduction: 10000 },
  });
  expect(resolvedTextBody(body).paragraphs[0]!.inlines[0]!.style.size).toBe(1850);
});

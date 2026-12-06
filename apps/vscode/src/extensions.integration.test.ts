import { CHART_ID, chartFromTsv } from "@ptica/extension-chart";
import { createFrame } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { documentExtensions, needsCustomSnapshot } from "./extensions.ts";

it("renders a snapshot only for custom elements that PowerPoint cannot show natively", () => {
  const extensions = documentExtensions();
  const data = chartFromTsv("項目\t件数\n前期\t2", "bar", "集計");
  const element = extensions.createElement(CHART_ID, "b", data, createFrame(0, 0, 3000000, 2000000));
  expect(needsCustomSnapshot(element, extensions)).toBe(false);
  expect(needsCustomSnapshot({ ...element, dataVersion: 2 }, extensions)).toBe(true);
});

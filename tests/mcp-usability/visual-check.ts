// Exercise the visual grader on a working chart and on a 1 pt frame containing exactly the same data.
import { join } from "node:path";
import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { createFrame, points } from "@ptica/extension-office/model";
import { build } from "esbuild";
import { expect } from "playwright/test";
import { test } from "../playwright/fixtures.ts";
import { fixture } from "./tasks.ts";

declare global {
  interface Window {
    grader: typeof import("./visual.ts");
  }
}

test("the chart grader detects illegible labels in the actual rendering", async ({ page }) => {
  const bundle = await build({
    entryPoints: [join(import.meta.dirname, "visual.ts")],
    platform: "browser",
    format: "iife",
    globalName: "grader",
    bundle: true,
    write: false,
    logLevel: "silent",
  });
  await page.addScriptTag({ content: bundle.outputFiles[0]!.text });
  const deck = fixture("native-chart");
  const chart = createChart(
    "editable",
    createFrame(points(50), points(100), points(460), points(210)),
    chartFromTsv("Month\tCount\nJanuary\t120\nFebruary\t135\nMarch\t160\nApril\t150", "bar", "Monthly inquiries"),
  );
  deck.slides[0]!.elements.push(chart);
  const issues = () => page.evaluate((deck) => window.grader.visualIssues("native-chart", deck), deck);
  expect(await issues()).toEqual([]);
  chart.frame.cx = points(1);
  chart.frame.cy = points(1);
  expect(await issues()).toContain("The chart title and month labels must be visible inside the chart.");
});

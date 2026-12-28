import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { parseArgs } from "node:util";
import { runPowerShell, windowsPath } from "./powerpoint.ts";
import { referencePolicy } from "./reference-policy.ts";

// Exercise these documents against both the browser print path and desktop Office.
export const printDecks = {
  regression: "tests/visual/regression-deck.ts",
  table: "tests/visual/table-deck.ts",
  media: "tests/visual/media-deck.ts",
  charts: "tests/visual/charts-deck.ts",
};

const textDecks = { fidelity: "tests/visual/fidelity-deck.ts", punctuation: "tests/visual/punctuation-deck.ts" };

export const desktopDecks = {
  ...textDecks,
  fonts: "tests/visual/fonts-deck.ts",
  shapes: "tests/visual/shapes-deck.ts",
  gradients: "tests/visual/gradients-deck.ts",
  fills: "tests/visual/fills-deck.ts",
  examples: "tests/visual/examples-deck.ts",
  "chart-examples": "tests/visual/chart-examples-deck.ts",
  ...printDecks,
};

async function checkChartEditing() {
  const { chartDeck } = await import("../../packages/ooxml/examples/chart-deck.ts");
  const { exportPptx, importPptx } = await import("../fixtures/office-sdk.ts");
  const { isChartElement } = await import("@ptica/extension-chart");
  const root = resolve("out/office-chart");
  mkdirSync(root, { recursive: true });
  const directory = mkdtempSync(resolve(root, "run-"));
  const fixture = chartDeck();
  const result = await exportPptx({ ...fixture, slides: fixture.slides.slice(0, 1) });
  assert.deepEqual(
    result.diagnostics.map(({ code, severity }) => [code, severity]),
    [["chart-layout-not-exported", "warning"]],
  );
  writeFileSync(resolve(directory, "input.pptx"), result.data);
  runPowerShell(resolve("tests/visual/edit-chart.ps1"), ["-Directory", windowsPath(directory)], {
    timeout: 90000,
    pidFile: resolve(directory, "powershell.pid"),
  });
  const chart = importPptx(readFileSync(resolve(directory, "edited.pptx"))).deck.slides[0]?.elements[0];
  assert.ok(isChartElement(chart));
  assert.deepEqual(
    chart.data.series.map((s) => s.values),
    [
      [37, 20, 15],
      [-2, 5, 3],
    ],
  );
  console.log("Desktop PowerPoint and Ptica reopened the edited bar chart with the expected series.");
}

async function main() {
  const { values } = parseArgs({ options: { reference: { type: "string", default: "desktop" }, "edit-chart": { type: "boolean" } } });
  const policy = referencePolicy(values.reference);
  if (policy.kind !== "desktop" && policy.kind !== "web") throw new Error("Choose desktop or web for the PowerPoint suite.");
  if (values["edit-chart"]) {
    if (policy.kind !== "desktop") throw new Error("Editing charts requires desktop PowerPoint and Excel.");
    return checkChartEditing();
  }
  const decks = policy.kind === "desktop" ? desktopDecks : textDecks;
  let failed = false;
  for (const [name, deck] of Object.entries(decks)) {
    const output = `out/visual-${policy.kind}/${name}`;
    for (const file of ["report.json", "report.html"]) rmSync(resolve(output, file), { force: true });
    let args = ["tests/visual/run.ts", "powerpoint", deck, output];
    if (policy.kind === "web") {
      const pdf = `out/${name}.pdf`;
      if (!existsSync(pdf)) {
        console.error(`Missing PowerPoint for the web PDF: ${pdf}`);
        failed = true;
        continue;
      }
      args = ["tests/visual/run.ts", "compare", deck, pdf, output, "--reference", "web"];
    }
    const result = spawnSync(process.execPath, args, { stdio: "inherit" });
    if (result.error) throw result.error;
    if (result.status !== 0) failed = true;
  }
  process.exitCode = failed ? 1 : 0;
}

if (import.meta.main) await main();

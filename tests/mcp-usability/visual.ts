// Inspect the actual rendering of a document in Chromium using slide-local geometry.

import type { Deck as StoredDeck } from "@ptica/core";
import { isChartElement } from "@ptica/extension-chart";
import { renderChart } from "@ptica/extension-chart/renderer";
import { type Deck, slideTheme } from "@ptica/extension-office/model";
import { vscodeEditorUi } from "../../apps/vscode/src/editor-ui.ts";
import { inspectView } from "../../apps/vscode/src/mcp-view.ts";
import type { Task } from "./tasks.ts";

const { sdk } = vscodeEditorUi();

export async function visualIssues(task: Task, deck: Deck): Promise<string[]> {
  const slide = task === "template-briefing" ? deck.slides.at(-1) : deck.slides.find((s) => s.id === "support");
  if (!slide) return [];
  if (task === "repair-overflow" || task === "template-briefing") {
    const result = await inspectView(sdk, deck as StoredDeck, slide.id);
    return result.issues
      .filter(
        (i) =>
          (task === "template-briefing" || i.elementId === "summary") && (i.code === "text-overflow" || i.code === "text-line-overlap"),
      )
      .map((i) => `${i.elementId}: ${i.code}`);
  }
  if (task !== "native-chart") return [];
  const chart = slide.elements.find(isChartElement);
  if (!chart) return [];
  const svg = renderChart(chart, document, slideTheme(deck, slide));
  const box = svg.viewBox.baseVal;
  svg.style.width = `${box.width}px`;
  svg.style.height = `${box.height}px`;
  document.body.append(svg);
  try {
    await document.fonts.ready;
    const bounds = svg.getBoundingClientRect();
    const nodes = Array.from(svg.querySelectorAll("text"));
    const seen: DOMRect[] = [];
    for (const label of [chart.data.title, ...chart.data.categories]) {
      const rect = nodes.find((n) => n.textContent === label)?.getBoundingClientRect();
      if (
        !rect ||
        rect.width <= 0 ||
        rect.height <= 0 ||
        rect.left < bounds.left ||
        rect.right > bounds.right ||
        rect.top < bounds.top ||
        rect.bottom > bounds.bottom
      )
        return ["The chart title and month labels must be visible inside the chart."];
      if (seen.some((r) => r.left < rect.right && rect.left < r.right && r.top < rect.bottom && rect.top < r.bottom))
        return ["The chart title and month labels must not overlap."];
      seen.push(rect);
    }
    return [];
  } finally {
    svg.remove();
  }
}

// @vitest-environment happy-dom

import { type ChartElement, createChart } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { afterEach, expect, it } from "vitest";
import { officeUi } from "./office-ui.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
async function change(root: ParentNode, label: string, value: string | boolean) {
  const node = root.querySelector<HTMLInputElement>(`.pg-inspector [aria-label="${label}"]`)!;
  expect(node, label).not.toBeNull();
  if (typeof value === "boolean") node.checked = value;
  else node.value = value;
  node.dispatchEvent(new Event("input", { bubbles: true }));
  node.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
}

it("says on the status line that inserting a chart needs a slide", () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck: createEmptyDeck(),
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    uiExtensions: officeUi,
  });
  const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="グラフ"]')!;
  menu.querySelector("summary")!.click();
  [...menu.querySelectorAll("button")].find((button) => button.textContent === "グラフを挿入")!.click();
  expect(ui.canvas.editor.deck.slides).toEqual([]);
  expect(ui.canvas.view.layout.status.textContent).toBe("この操作にはスライドが必要です");
});

it("系列別のラベルを編集し、全体の設定へ戻せる", async () => {
  const deck = createEmptyDeck();
  const color = { kind: "theme", value: "accent1" } as const;
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 4000000, 3000000), {
        kind: "bar",
        title: "",
        categories: ["項目"],
        series: [
          { name: "甲", values: [10], color },
          { name: "乙", values: [20], color },
        ],
      }),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck,
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    uiExtensions: officeUi,
  });
  ui.canvas.select(["c"]);
  await frame();
  // A host that renders adds the Office renderers; without them the chart shows as an unsupported element.
  expect(root.querySelector('.cx-element[data-element-id="c"] svg')).not.toBeNull();
  expect(root.textContent).not.toContain("未対応の要素");
  const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
  expect(root.querySelector('[aria-label="甲の値を表示"]')!.closest("[hidden]")).not.toBeNull();
  await change(root, "甲のラベル設定", "custom");
  expect(root.querySelector('[aria-label="甲の値を表示"]')!.closest("[hidden]")).toBeNull();
  await change(root, "甲の系列名を表示", true);
  await change(root, "甲の区切り", "|");
  await change(root, "乙のラベル設定", "hidden");
  expect(chart().series[0]!.dataLabels).toMatchObject({ value: true, seriesName: true, separator: "|" });
  expect(chart().series[1]!.dataLabels).toBeNull();
  await change(root, "甲のラベル設定", "inherit");
  expect(chart().series[0]).not.toHaveProperty("dataLabels");
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(chart().series[0]!.dataLabels).toMatchObject({ seriesName: true, separator: "|" });
});

it("グラフの向き・重ね方・系列ごとの種類・第2軸を設定し、種類を変えると使えない指定を外す", async () => {
  const deck = createEmptyDeck();
  const color = { kind: "theme" as const, value: "accent1" as const };
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 4000000, 3000000), {
        kind: "bar",
        title: "",
        categories: ["A", "B"],
        series: [
          { name: "a", values: [1, 2], color },
          { name: "b", values: [3, 4], color },
        ],
      }),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck,
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    uiExtensions: officeUi,
  });
  ui.canvas.select(["c"]);
  await frame();
  const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
  await change(root, "棒の向き", "horizontal");
  await change(root, "重ね方", "percentStacked");
  expect(chart()).toMatchObject({ direction: "horizontal", grouping: "percentStacked" });
  await change(root, "bの種類", "line");
  await change(root, "bを第2軸に表示", true);
  // 折れ線を混ぜた複合グラフは縦棒で表す。
  expect(chart()).toMatchObject({ grouping: "percentStacked", series: [{ name: "a" }, { name: "b", kind: "line", secondaryAxis: true }] });
  expect(chart()).not.toHaveProperty("direction");
  await change(root, "グラフの形式", "radar");
  expect(chart()).toEqual({
    kind: "radar",
    title: "",
    categories: ["A", "B"],
    series: [
      { name: "a", values: [1, 2], color },
      { name: "b", values: [3, 4], color },
    ],
  });
  await change(root, "レーダーの形", "filled");
  expect(chart().radarStyle).toBe("filled");
  while (ui.canvas.editor.canUndo) ui.canvas.undo();
  expect(chart()).toEqual((deck.slides[0]!.elements[0] as ChartElement).data);
});

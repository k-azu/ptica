// @vitest-environment happy-dom

import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { insertionFrame } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it } from "vitest";
import { nextFrame as frame, setField } from "../../../tests/fixtures/panel.ts";
import { CHART_ID, type ChartElement, createChart } from "./index.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
async function change(root: ParentNode, label: string, value: string | boolean) {
  const node = root.querySelector<HTMLInputElement>(`.pg-inspector [aria-label="${label}"]`)!;
  expect(node, label).not.toBeNull();
  await setField(node, value);
}

it("inserts a chart of the chosen kind through create at its aspect ratio, adding the first slide of an empty document", () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck: createEmptyDeck(),
    sdk: createEditorSdk(officeEditorExtension),
  });
  const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="グラフ"]')!;
  menu.querySelector("summary")!.click();
  const kind = menu.querySelector<HTMLSelectElement>('[aria-label="グラフの種類"]')!;
  kind.value = "line";
  [...menu.querySelectorAll("button")].find((button) => button.textContent === "グラフを挿入")!.click();
  const deck = ui.canvas.editor.deck;
  const [chart] = deck.slides.flatMap((slide) => slide.elements) as ChartElement[];
  expect(deck.slides).toHaveLength(1);
  expect(chart).toMatchObject({
    extension: CHART_ID,
    name: "グラフ",
    frame: insertionFrame(deck.slideSize, { aspectRatio: 1.6 }),
    data: { kind: "line" },
  });
  expect(ui.canvas.state.selection).toEqual([chart!.id]);
});

it("gives one series labels of its own, hides them, and goes back to those of the chart", async () => {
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
    sdk: createEditorSdk(officeEditorExtension),
  });
  ui.canvas.select(["c"]);
  await frame();
  // The Office bundle includes the chart renderers; without them the chart shows as an unsupported element.
  expect(root.querySelector('.cx-element[data-element-id="c"] svg')).not.toBeNull();
  expect(root.textContent).not.toContain("未対応の要素");
  const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
  expect(root.querySelector('[aria-label="甲の値を表示"]')).toBeNull();
  await change(root, "甲のラベル設定", "custom");
  expect(root.querySelector('[aria-label="甲の値を表示"]')).not.toBeNull();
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

it("sets the direction, the stacking, the kinds of the series and the second axis, and drops what another kind cannot have", async () => {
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
    sdk: createEditorSdk(officeEditorExtension),
  });
  ui.canvas.select(["c"]);
  await frame();
  const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
  await change(root, "棒の向き", "horizontal");
  await change(root, "重ね方", "percentStacked");
  expect(chart()).toMatchObject({ direction: "horizontal", grouping: "percentStacked" });
  await change(root, "bの種類", "line");
  await change(root, "bを第2軸に表示", true);
  // Bars beside a line stand upright.
  expect(chart()).toMatchObject({ grouping: "percentStacked", series: [{ name: "a" }, { name: "b", kind: "line", secondaryAxis: true }] });
  expect(chart()).not.toHaveProperty("direction");
  await change(root, "グラフの種類", "radar");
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

it("keeps the focus on the field of the axis that changed, and names the fields of each axis apart", async () => {
  const color = { kind: "theme" as const, value: "accent1" as const };
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 4000000, 3000000), {
        kind: "bar",
        title: "",
        categories: ["A", "B"],
        series: [
          { name: "a", values: [1, 2], color },
          { name: "b", values: [3, 4], color, kind: "line", secondaryAxis: true },
        ],
      }),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  ui.canvas.select(["c"]);
  await frame();
  const section = (summary: string) =>
    [...root.querySelectorAll<HTMLDetailsElement>(".pg-inspector details")].find(
      (d) => d.querySelector("summary")?.textContent === summary,
    )!;
  const hidden = section("値の軸").querySelector<HTMLInputElement>('input[type="checkbox"]')!;
  hidden.focus();
  hidden.checked = true;
  hidden.dispatchEvent(new Event("input", { bubbles: true }));
  hidden.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  await frame();
  expect((ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data.valueAxis?.hidden).toBe(true);
  expect(document.activeElement?.closest("details")?.querySelector("summary")?.textContent).toBe("値の軸");
  // Each axis has the same fields, which a screen reader tells apart by their accessible names.
  const names = ["分類の軸", "値の軸", "第2軸"].flatMap((axis) =>
    [...section(axis).querySelectorAll("input, select")].map((field) => field.getAttribute("aria-label")),
  );
  expect(new Set(names).size).toBe(names.length);
});

it("changes only the settings that the person touched when an agent changed the chart since the panel was drawn", async () => {
  const deck = createEmptyDeck();
  const color = { kind: "theme", value: "accent1" } as const;
  const red = { kind: "rgb", value: "FF0000" } as const;
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 4000000, 3000000), {
        kind: "bar",
        title: "Old",
        categories: ["A"],
        dataLabels: { value: true, category: false, percent: false },
        series: [{ name: "a", values: [1], color, dataLabels: { value: true, category: false, percent: false } }],
      }),
    ]),
  );
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  ui.canvas.select(["c"]);
  await frame();
  const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
  /** The agent writes data while the person has typed into the field and not applied it. */
  const apply = async (label: string, value: string | boolean, data: ChartElement["data"]) => {
    const node = root.querySelector<HTMLInputElement>(`.pg-inspector [aria-label="${label}"]`)!;
    node.focus();
    node.dispatchEvent(new Event("input", { bubbles: true }));
    const operations = [{ type: "setCustomData" as const, elementId: "c", dataVersion: 1, data }];
    expect(ui.canvas.editor.transact({ operations, origin: "external" })).toMatchObject({ ok: true });
    await change(root, label, value);
  };
  await apply("グラフのタイトル", "Mine", { ...chart(), series: [{ ...chart().series[0]!, values: [9], color: red }] });
  expect(chart()).toMatchObject({ title: "Mine", series: [{ values: [9], color: red }] });
  await apply("ラベルに系列名を表示", true, { ...chart(), dataLabels: { value: true, category: true, percent: false } });
  expect(chart().dataLabels).toMatchObject({ category: true, seriesName: true });
  await apply("aの系列名を表示", true, {
    ...chart(),
    series: [{ ...chart().series[0]!, dataLabels: { value: true, category: true, percent: false } }],
  });
  expect(chart().series[0]!.dataLabels).toMatchObject({ category: true, seriesName: true });
  // The style numbers of PowerPoint have no field, since nothing on the screen shows them, and stay in the document.
  await apply("凡例", "none", { ...chart(), style: { legacy: 7 } });
  expect(chart().style).toEqual({ legacy: 7 });
});

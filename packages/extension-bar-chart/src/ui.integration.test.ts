// @vitest-environment happy-dom
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { BAR_CHART_ID } from "./model.ts";
import { barChartEditorExtension } from "./ui.ts";

let ui: StandardEditor;
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

it("changes only the value that the person typed when an agent changed another one since the panel was drawn", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(barChartEditorExtension) });
  const points = [
    { label: "A", value: 10 },
    { label: "B", value: 20 },
  ];
  ui.canvas.insert({ kind: "custom", extension: BAR_CHART_ID, input: { title: "", seriesName: "S", points }, name: "Chart" });
  const chart = () => ui.canvas.editor.deck.slides[0]!.elements[0]!;
  const input = root.querySelector<HTMLInputElement>('.pg-inspector [aria-label="A"]')!;
  input.focus();
  input.value = "15";
  input.dispatchEvent(new Event("input", { bubbles: true }));
  const { editor } = ui.canvas;
  const operations = editor.command("barChart.setValues", { elementId: chart().id, values: [10, 99] });
  expect(editor.transact({ operations, origin: "external" })).toMatchObject({ ok: true });
  input.dispatchEvent(new Event("change", { bubbles: true }));
  expect(chart()).toMatchObject({ data: { points: [{ value: 15 }, { value: 99 }] } });
});

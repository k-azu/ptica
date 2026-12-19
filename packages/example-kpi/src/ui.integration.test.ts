// @vitest-environment happy-dom
import { StandardEditor } from "@ptica/editor-ui";
import { type CustomElement, createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { createRenderSdk } from "@ptica/sdk/render";
import { afterEach, expect, it } from "vitest";
import { createKpi, kpiExtension } from "./index.ts";
import { createKpiRenderers } from "./renderer.ts";
import { kpiUi } from "./ui.ts";

let editor: StandardEditor | undefined;
let root: HTMLDivElement | undefined;
afterEach(() => {
  editor?.dispose();
  root?.remove();
  editor = undefined;
  root = undefined;
});

const data = { title: "売上", value: 120, unit: "億円", color: "1F6FEB" };

function open() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createKpi("kpi", createFrame(0, 0, 2600000, 1400000), data)]));
  root = document.createElement("div");
  document.body.append(root);
  editor = new StandardEditor(root, {
    deck,
    sdk: createRenderSdk({ ...kpiExtension, renderers: createKpiRenderers() }),
    uiExtensions: [kpiUi],
  });
  editor.canvas.select(["kpi"]);
  const host = root;
  return {
    canvas: editor.canvas,
    kpi: () => editor!.canvas.editor.deck.slides[0]!.elements[0] as CustomElement,
    change(label: string, value: string) {
      const input = host.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;
      input.value = value;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
    },
  };
}

it("keeps the KPI value when the value field is cleared", () => {
  const { canvas, kpi, change } = open();
  change("KPIの値", "");
  expect(kpi().data).toEqual(data);
  expect(canvas.editor.canUndo).toBe(false);
});

it("does not write other fields while the value field is empty", () => {
  const { canvas, kpi, change } = open();
  change("KPIの値", "");
  change("KPIの単位", "万円");
  expect(kpi().data).toEqual(data);
  expect(canvas.editor.canUndo).toBe(false);
});

it("writes a KPI value typed into the value field", () => {
  const { kpi, change } = open();
  change("KPIの値", "-4.5");
  expect(kpi().data).toEqual({ ...data, value: -4.5 });
});

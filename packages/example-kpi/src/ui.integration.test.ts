// @vitest-environment happy-dom
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { type CustomElement, createEmptyDeck, createFrame, createSlide, points } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { createKpi, KPI_ID } from "./index.ts";
import { kpiEditorExtension } from "./ui.ts";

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
    sdk: createEditorSdk(kpiEditorExtension),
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

it("writes the other fields and keeps the KPI value while the value field is empty", () => {
  const { kpi, change } = open();
  change("KPIの値", "");
  change("KPIの単位", "万円");
  expect(kpi().data).toEqual({ ...data, unit: "万円" });
});

it("writes a KPI value typed into the value field", () => {
  const { kpi, change } = open();
  change("KPIの値", "-4.5");
  expect(kpi().data).toEqual({ ...data, value: -4.5 });
});

it("inserts a KPI card at 260 x 140 pt, centered on the slide", () => {
  const { canvas } = open();
  canvas.execute([{ type: "deleteElement", elementId: "kpi" }], "delete");
  canvas.insert({ kind: "custom", extension: KPI_ID, input: data, name: "KPIカード" });
  const [inserted] = canvas.editor.deck.slides[0]!.elements as CustomElement[];
  expect(inserted).toMatchObject({ extension: KPI_ID, data });
  expect(canvas.editor.deck.slideSize).toEqual({ cx: points(960), cy: points(540) });
  expect(inserted!.frame).toEqual(createFrame(points(350), points(200), points(260), points(140)));
});

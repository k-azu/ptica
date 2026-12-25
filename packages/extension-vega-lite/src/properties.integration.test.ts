// @vitest-environment happy-dom

import { SlideCanvas } from "@ptica/canvas";
import type { EditorUiContext } from "@ptica/editor-ui";
import {
  createDeck,
  createFrame,
  createSlide,
  Editor,
  type JsonValue,
  locateElement,
  type SlideElement,
} from "@ptica/extension-office/app-api";
import { CustomRendererRegistry } from "@ptica/renderer/adapter";
import { afterEach, expect, it, vi } from "vitest";
import { createVegaLite, createVegaLiteExtensions, sampleVegaLiteSpec, VEGA_LITE_ID } from "./index.ts";
import { vegaLiteEditorExtension } from "./ui.ts";

let canvas: SlideCanvas;
/** The sections of Vega-Lite charts in the format panel, as StandardEditor asks for them. */
const extension = vegaLiteEditorExtension.ui[0]!;
function draw(host: HTMLElement, element: SlideElement): () => void {
  const releases = extension.sections!(element, uiOf(canvas))!.map((section) => section.render(host));
  return () => {
    for (const release of releases) release?.();
  };
}
let dispose: (() => void) | undefined;
/** The editing context that StandardEditor gives the sections of a UI extension. */
const uiOf = (canvas: SlideCanvas): EditorUiContext => ({
  canvas,
  edit: (run, label) => canvas.editStructure(() => canvas.editor.storeDrawingOperations(run(canvas.editor.drawingDeck())), { label }),
  showSection: () => {},
  openData: () => {},
  part: () => undefined,
});
afterEach(() => {
  dispose?.();
  canvas?.dispose();
  document.body.replaceChildren();
});
function setup(captureData: () => Promise<JsonValue> = async () => ({ spec: sampleVegaLiteSpec })) {
  const element = createVegaLite("chart", createFrame(0, 0, 6000000, 4000000), structuredClone(sampleVegaLiteSpec));
  const deck = createDeck();
  deck.slides.push(createSlide("s", [element]));
  const root = document.createElement("div");
  const host = document.createElement("div");
  document.body.append(root, host);
  canvas = new SlideCanvas(root, {
    editor: new Editor(deck, { extensions: createVegaLiteExtensions() }),
    customRenderers: new CustomRendererRegistry([
      {
        id: VEGA_LITE_ID,
        version: 1,
        interactive: true,
        create(_element, context) {
          const node = context.document.createElement("div");
          return { element: node, update() {}, dispose() {}, captureData };
        },
      },
    ]),
  });
  canvas.select([element.id]);
  dispose = draw(host, element);
  const button = (name: string) =>
    [...host.querySelectorAll("button")].find((node) => (node.getAttribute("aria-label") ?? node.textContent) === name)!;
  return {
    host,
    button,
    data: () => {
      const current = locateElement(canvas.editor.deck, element.id)!.element;
      if (current.type !== "custom") throw new Error("No chart");
      return current.data;
    },
  };
}
it("keeps and restores what the chart shows only while the person operates it, which one button turns on and off", () => {
  const { host, button } = setup();
  expect(button("今の表示を保つ").disabled).toBe(true);
  expect(button("保った表示に戻す").disabled).toBe(true);
  expect(
    extension.sections!(locateElement(canvas.editor.deck, "chart")!.element, uiOf(canvas))!.map(({ title, open }) => [title, !!open]),
  ).toEqual([
    ["グラフ", true],
    ["初めの値", true],
    ["仕様（JSON）", false],
  ]);
  button("グラフを操作").click();
  expect(canvas.state.mode).toEqual({ kind: "custom", elementId: "chart" });
  expect(button("グラフの操作を終える").getAttribute("aria-pressed")).toBe("true");
  expect(button("今の表示を保つ").disabled).toBe(false);
  // What it does is in the tooltip and for a screen reader, and takes no place in the panel.
  expect(button("グラフの操作を終える").title).toBe("グラフの中を直接操作できます。終えると、保っていない操作は元に戻ります");
  expect(host.querySelector(".pg-field-help")).toBeNull();
  button("グラフの操作を終える").click();
  expect(canvas.state.mode).toEqual({ kind: "select" });
  expect(button("今の表示を保つ").disabled).toBe(true);
  canvas.startCustomInteraction("chart");
  expect(button("グラフの操作を終える")).toBeDefined();
  canvas.exitMode("custom");
  expect(button("グラフを操作")).toBeDefined();
});
it("keeps the view once while it is being read, and undoes it", async () => {
  let resolve!: (value: JsonValue) => void;
  const capture = vi.fn(
    () =>
      new Promise<JsonValue>((done) => {
        resolve = done;
      }),
  );
  const { button, data } = setup(capture);
  button("グラフを操作").click();
  const before = data();
  button("今の表示を保つ").click();
  button("表示を保存中…").click();
  expect(capture).toHaveBeenCalledTimes(1);
  expect(button("グラフの操作を終える").disabled).toBe(true);
  expect(button("保った表示に戻す").disabled).toBe(true);
  const next = structuredClone(sampleVegaLiteSpec);
  next.params = [{ name: "minimum", value: 30 }];
  resolve({ spec: next });
  await vi.waitFor(() => expect(button("今の表示を保つ")?.disabled).toBe(false));
  expect(data()).toEqual({ spec: next });
  canvas.undo();
  expect(data()).toEqual(before);
});
it("tells of a state that could not be captured, and lets the person save again", async () => {
  const { button } = setup(async () => {
    throw new Error("Cannot keep a selection of several views");
  });
  button("グラフを操作").click();
  button("今の表示を保つ").click();
  await vi.waitFor(() => expect(button("今の表示を保つ")?.disabled).toBe(false));
  expect(canvas.view.layout.status.textContent).toContain("グラフの表示状態を保存できませんでした");
});
it("keeps the document and the typed text when it is not JSON, and applies it once it is corrected", () => {
  const { host, button, data } = setup();
  const before = data();
  const input = host.querySelector("textarea")!;
  input.value = "{";
  button("仕様を適用").click();
  expect(input.getAttribute("aria-invalid")).toBe("true");
  expect(host.querySelector(".pg-field-problem")!.textContent).toContain("JSON として読めません");
  expect(input.value).toBe("{");
  expect(data()).toEqual(before);
  const next = { ...sampleVegaLiteSpec, title: "Updated" };
  input.value = JSON.stringify(next);
  button("仕様を適用").click();
  expect(input.hasAttribute("aria-invalid")).toBe(false);
  expect(data()).toEqual({ spec: next });
});
it("names the initial value and applies the JSON value that the person types", () => {
  const { host, button, data } = setup();
  const input = host.querySelector("input")!;
  expect(input.closest("label")!.textContent).toBe("minimum");
  input.value = "35";
  button("minimumの初期値を適用").click();
  expect(data()).toMatchObject({ spec: { params: [{ name: "minimum", value: 35 }] } });
});

it("shows why an initial value or a specification cannot be applied, and keeps the document", () => {
  const { host, button, data } = setup();
  const before = data();
  const shown = () => [...host.querySelectorAll(".pg-field-problem")].map((node) => node.textContent);
  const value = host.querySelector("input")!;
  value.value = "{";
  button("minimumの初期値を適用").click();
  expect(shown()).toEqual([expect.stringContaining("JSON として読めません")]);
  value.value = "35";
  button("minimumの初期値を適用").click();
  expect(shown()).toEqual([]);
  canvas.undo();
  const spec = host.querySelector("textarea")!;
  spec.value = JSON.stringify({ ...sampleVegaLiteSpec, data: { url: "https://example.com/data.csv" } });
  button("仕様を適用").click();
  expect(shown()).toEqual([expect.stringContaining("外部の URL")]);
  expect(spec.getAttribute("aria-invalid")).toBe("true");
  expect(data()).toEqual(before);
});

it("builds the panel again without writing out an unchanged specification", () => {
  setup();
  const element = locateElement(canvas.editor.deck, "chart")!.element;
  if (element.type !== "custom") throw new Error("Expected a custom chart.");
  const build = () => {
    const host = document.createElement("div");
    document.body.append(host);
    draw(host, element)();
    return host.querySelector<HTMLTextAreaElement>("textarea.pg-chart-data")!.value;
  };
  const text = build();
  expect(JSON.parse(text)).toEqual(sampleVegaLiteSpec);
  // The panel is built again after each edit. The frozen specification of the Editor is written out once.
  const stringify = vi.spyOn(JSON, "stringify");
  expect(build()).toBe(text);
  const { data } = element;
  const spec = data && typeof data === "object" && !Array.isArray(data) ? data.spec : undefined;
  expect(spec).toBeDefined();
  expect(stringify.mock.calls.some(([value]) => value === spec)).toBe(false);
  stringify.mockRestore();
});

it("shows the current specification when it is not frozen all the way down or is not an object", () => {
  setup();
  const element = locateElement(canvas.editor.deck, "chart")!.element;
  if (element.type !== "custom") throw new Error("Expected a custom chart.");
  const build = (spec: unknown) => {
    const host = document.createElement("div");
    document.body.append(host);
    draw(host, { ...element, data: { spec } } as typeof element)();
    return host.querySelector<HTMLTextAreaElement>("textarea.pg-chart-data")!.value;
  };
  // A specification frozen only at the top can still change inside.
  const spec = Object.freeze(structuredClone(sampleVegaLiteSpec) as Record<string, unknown>);
  expect(JSON.parse(build(spec))).toEqual(sampleVegaLiteSpec);
  (spec.encoding as Record<string, unknown>).changed = true;
  expect(JSON.parse(build(spec))).toEqual(spec);
  // A document that the Vega-Lite extension does not check can hold any JSON value.
  expect(build("x")).toBe('"x"');
});

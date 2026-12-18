// @vitest-environment happy-dom
// The canvas draws the static images of custom elements for its outputs, and draws them ahead when the host asks.
import { type CustomElement, createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/core/engine";
import { type CustomRenderer, CustomRendererRegistry } from "@ptica/renderer";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { SlideCanvas } from "./index.ts";

const PNG = Uint8Array.from(
  atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg=="),
  (char) => char.charCodeAt(0),
);

const canvases: SlideCanvas[] = [];
beforeEach(() => {
  // happy-dom has no font set. The canvas listens to it, and drawing waits for it.
  if (!document.fonts) {
    const fonts = Object.assign(new EventTarget(), { ready: Promise.resolve() });
    Object.defineProperty(document, "fonts", { value: fonts, configurable: true });
  }
  vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
});
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
  vi.useRealTimers();
});

function mount(drawStaticImagesAhead?: boolean) {
  const element: CustomElement = {
    type: "custom",
    id: "chart",
    name: "Chart",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:static",
    dataVersion: 1,
    data: { value: 1 },
    references: { assets: {}, elements: {} },
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [element]));
  const render = vi.fn<NonNullable<CustomRenderer["static"]>["render"]>(async () => ({ data: PNG, pixelWidth: 1, pixelHeight: 1 }));
  const customRenderers = new CustomRendererRegistry([
    {
      id: "test:static",
      version: 1,
      static: { revision: "1", render },
      create: () => ({ element: document.createElement("div"), update() {}, dispose() {} }),
    },
  ]);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, {
    editor: new Editor(deck),
    customRenderers,
    ...(drawStaticImagesAhead === undefined ? {} : { drawStaticImagesAhead }),
  });
  canvases.push(canvas);
  const drawChart = () => canvas.output.drawStaticImages(canvas.editor.drawingDeck(), {}, new Set(["chart"]));
  return { canvas, render, drawChart };
}

it("draws the static images ahead once edits pause, and its outputs use them", async () => {
  const { canvas, render, drawChart } = mount(true);
  // A second after the last edit, and a moment for the page to do its other work first.
  await vi.advanceTimersByTimeAsync(1010);
  expect(render).toHaveBeenCalledOnce();
  const prepared = await drawChart();
  expect(render).toHaveBeenCalledOnce();
  expect(prepared.deck.slides[0]!.elements[0]!.type).toBe("image");

  // Resizing changes the image.
  const resize = (cx: number) =>
    expect(
      canvas.editor.transact({
        operations: [{ type: "setElementProps", elementId: "chart", props: { frame: createFrame(0, 0, cx, 1000000) } }],
      }).ok,
    ).toBe(true);
  resize(2000000);
  await vi.advanceTimersByTimeAsync(500);
  resize(3000000);
  await vi.advanceTimersByTimeAsync(999);
  // The second edit put off drawing the first.
  expect(render).toHaveBeenCalledOnce();
  await vi.advanceTimersByTimeAsync(10);
  expect(render.mock.calls.map(([element]) => element.frame.cx)).toEqual([1000000, 3000000]);
  await drawChart();
  expect(render).toHaveBeenCalledTimes(2);
});

it("draws the static images only for an output unless the host asks it to draw ahead", async () => {
  const { render, drawChart } = mount();
  await vi.advanceTimersByTimeAsync(2000);
  expect(render).not.toHaveBeenCalled();
  await drawChart();
  await drawChart();
  expect(render).toHaveBeenCalledTimes(2);
});

it("stops drawing ahead when it is disposed", async () => {
  const { canvas, render } = mount(true);
  canvas.dispose();
  await vi.advanceTimersByTimeAsync(2000);
  expect(render).not.toHaveBeenCalled();
});

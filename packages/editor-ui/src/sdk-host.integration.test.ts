// @vitest-environment happy-dom
import { officeExtension } from "@ptica/extension-office";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { disposeRenderedSlide } from "@ptica/renderer";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk, type EditorSdk } from "./editor-sdk.ts";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

const editors: StandardEditor[] = [];
function mount(options: StandardEditorOptions) {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, options);
  editors.push(ui);
  return { ui, root };
}
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
});

function starDeck() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("star", "star5", createFrame(0, 0, 1000000, 1000000))]));
  return deck;
}

it("gives the root the class that the style sheet lays out, keeping the classes that the host added", () => {
  const { root } = mount({ deck: createEmptyDeck() });
  expect([...root.classList]).toEqual(["ptica-editor"]);
  const styled = document.createElement("div");
  styled.className = "host-frame ptica-editor";
  document.body.append(styled);
  editors.push(new StandardEditor(styled, { deck: createEmptyDeck() }));
  expect([...styled.classList]).toEqual(["host-frame", "ptica-editor"]);
});

it.each(["発表を開始", "発表者ビュー"])("%s で編集画面と同じ星形を描く", (label) => {
  const sdk = createEditorSdk(officeRenderExtension);
  const { ui, root } = mount({ deck: starDeck(), sdk });
  const button = [...root.querySelectorAll("button")].find((b) => (b.getAttribute("aria-label") ?? b.textContent) === label)!;
  button.click();
  const slide = document.querySelector<HTMLElement>(".pg-presentation .cx-slide")!;
  const expected = sdk.renderSlide(sdk.storeDocument(starDeck()), "s", { document, width: Number.parseFloat(slide.style.width) });
  try {
    const selector = '[data-element-id="star"] path';
    const outline = expected.querySelector(selector)!.getAttribute("d");
    expect(outline).toBeTruthy();
    expect(ui.canvas.editor.deck.slides[0]!.elements[0]).toMatchObject({ geometry: "rect" });
    expect(slide.querySelector(selector)!.getAttribute("d")).toBe(outline);
  } finally {
    disposeRenderedSlide(expected);
  }
});

it("Office の星形を基本ホストで開いて移動し、保存後に Office ホストで元の輪郭と新しい位置を読める", async () => {
  const { ui: office } = mount({ deck: starDeck(), sdk: createEditorSdk(officeRenderExtension) });
  const { ui: basic } = mount({ deck: createEmptyDeck() });
  await basic.open(office.save());
  const shape = basic.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(shape).toMatchObject({ geometry: "rect", geometryExtension: { data: { geometry: "star5" } } });
  expect(
    basic.canvas.execute([{ type: "setElementProps", elementId: shape.id, props: { frame: { ...shape.frame, x: 45000 } } }], "移動"),
  ).toBe(true);
  await office.open(basic.save());
  expect(office.canvas.editor.drawingDeck().slides[0]!.elements[0]).toMatchObject({ geometry: "star5", frame: { x: 45000 } });
});

it("applies the line spacing of a host's diagram extension to the canvas, the thumbnails and the presentation", async () => {
  const diagrams = createEditorSdk({ id: "example.diagram", diagramTextIds: (group) => new Set([group.binding!.elements.text!]) });
  // happy-dom measures no fonts, so the canvas options of the SDK gain metrics with a line gap that diagram text adds.
  const sdk: EditorSdk = {
    ...diagrams,
    canvasOptions: () => {
      const options = diagrams.canvasOptions();
      const fontMetrics = () => ({ ascent: 0.985, descent: 0.302, lineGap: 0.5 });
      return { ...options, configureRendering: (base) => ({ ...options.configureRendering(base), fontMetrics }) };
    },
  };
  const child = createTextBox("child", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("本文")])]));
  const group = createGroup("diagram", [child], {
    binding: { extension: "example.diagram", dataVersion: 1, data: {}, elements: { text: child.id } },
  });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [group]));
  const { root } = mount({ deck, sdk });
  function lineHeight(container: string) {
    return Number(document.querySelector<HTMLElement>(`${container} [data-element-id="child"] .cx-p`)!.style.lineHeight);
  }
  expect(lineHeight(".pg-canvas")).toBeCloseTo(1.7);
  // Thumbnails are drawn in idle time after the deck opens.
  await vi.waitFor(() => expect(lineHeight(".pg-thumb")).toBeCloseTo(1.7));
  root.querySelector<HTMLButtonElement>('[aria-label="発表を開始"]')!.click();
  expect(lineHeight(".pg-presentation")).toBeCloseTo(1.7);
});

it("checks the drawing view once when it opens a document, and still rejects an invalid one", () => {
  // Count the drawing view checks. Storing the document for the Editor must leave the check to the Editor.
  let checks = 0;
  const reuse = officeExtension.drawing.diagnosticReuse;
  const validate: typeof reuse.validate = (view) => {
    checks++;
    return reuse.validate(view);
  };
  const model = {
    ...reuse.model,
    checks: {
      ...reuse.model.checks,
      deck: (value: unknown) => {
        checks++;
        return reuse.model.checks.deck!(value);
      },
    },
  };
  const sdk = createEditorSdk({
    ...officeRenderExtension,
    drawing: { ...officeExtension.drawing, validate, diagnosticReuse: { ...reuse, validate, model } },
  });
  const { ui } = mount({ deck: starDeck(), sdk });
  expect(checks).toBe(1);
  ui.replaceDocument(starDeck(), {});
  expect(checks).toBe(2);
  const editor = ui.canvas.editor;
  const invalid = starDeck();
  invalid.slides.push(createSlide("s"));
  expect(() => ui.replaceDocument(invalid, {})).toThrow("duplicate-id");
  expect(ui.canvas.editor).toBe(editor);
});

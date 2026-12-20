// @vitest-environment happy-dom

import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

it("既定のギャラリーで三角形を選び、確定・Undoを基本Editorで行う", async () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  try {
    expect(ui.canvas.editor.drawingCapabilities).toEqual({ gradients: "basic", geometries: "basic" });
    const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="図形"]')!;
    menu.open = true;
    await vi.waitFor(() => expect(menu.querySelector('[data-geometry="triangle"]')).not.toBeNull());
    expect(menu.querySelector('[data-geometry="rightArrow"]')).toBeNull();
    menu.querySelector<HTMLButtonElement>('[data-geometry="triangle"]')!.click();
    expect(ui.canvas.editor.deck.slides[0]?.elements[0]).toMatchObject({ geometry: "triangle" });
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
    menu.open = true;
    menu.querySelector<HTMLButtonElement>('[data-geometry="autoConnector"]')!.click();
    expect(ui.canvas.editor.deck.slides[0]?.elements[0]).toMatchObject({ geometry: "line", routing: "auto", connectorPath: { axis: "x" } });
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
  } finally {
    ui.dispose();
    root.remove();
  }
});

it("shows only the basic shapes, tables and text without the Office UI, even for an Office document", {
  timeout: HEAVY_TEST_TIMEOUT,
}, async () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  // The model includes the Office extension, but the screen shows only the UI that the SDK registers.
  const ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeRenderExtension) });
  try {
    const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="図形"]')!;
    expect([...menu.querySelectorAll("button")]).toHaveLength(0);
    expect(root.querySelector('details[data-command-menu="グラフ"]')).toBeNull();
    menu.open = true;
    await vi.waitFor(() => expect(menu.querySelector('[data-geometry="ellipse"]')).not.toBeNull());
    expect(menu.querySelector('[data-geometry="star5"]')).toBeNull();
    menu.querySelector<HTMLButtonElement>('[data-geometry="ellipse"]')!.click();
    ui.canvas.tables.insert();
    ui.canvas.insertBasic("text");
    expect(ui.canvas.editor.deck.slides[0]!.elements.map((el) => el.type)).toEqual(["shape", "table", "shape"]);
    const shape = ui.canvas.editor.deck.slides[0]!.elements[0]!;
    ui.canvas.exitMode("text");
    ui.canvas.select([shape.id]);
    await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
    // The format panel of basic elements works with its built-in fields alone.
    expect(root.querySelector('.pg-inspector [aria-label="塗りの種類"]')).not.toBeNull();
    expect(root.textContent).not.toContain("頂点を編集");
    ui.canvas.undo();
    ui.canvas.undo();
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
  } finally {
    ui.dispose();
    root.remove();
  }
});

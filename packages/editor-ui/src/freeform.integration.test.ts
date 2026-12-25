// @vitest-environment happy-dom

import {
  createEmptyDeck,
  createFrame,
  createFreeform,
  createShape,
  createSlide,
  customGeometryVertices,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { expect, it } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

it("bends a curve by a control point with the keys, and undoes it", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("curve", "rect", createFrame(0, 0, 2000000, 1000000), {
        customGeometry: {
          adjustments: [],
          guides: [],
          handles: [],
          connections: [],
          rect: ["l", "t", "r", "b"],
          paths: [
            {
              w: "100",
              h: "100",
              commands: [
                ["moveTo", "0", "100"],
                ["cubicBezTo", "0", "0", "100", "0", "100", "100"],
              ],
            },
          ],
        },
      }),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeRenderExtension) });
  try {
    ui.canvas.select(["curve"]);
    expect(root.querySelector('[data-handle^="adjust:"]')).toBeNull();
    ui.canvas.startVertexEditing("curve");
    // The control points of a curve show while the person works on it or on one of its ends.
    expect(root.querySelector('[data-handle="adjust:1"]')).toBeNull();
    root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
    const handle = root.querySelector<HTMLButtonElement>('[data-handle="adjust:1"]')!;
    expect(handle).not.toBeNull();
    const before = ui.canvas.editor.deck;
    handle.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
    const shape = ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement;
    expect(customGeometryVertices(shape)[1]!.x).toBeGreaterThan(0);
    expect(ui.canvas.editor.undo()?.ok).toBe(true);
    expect(ui.canvas.editor.deck).toEqual(before);
    root.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(ui.canvas.state.mode).toEqual({ kind: "select" });
  } finally {
    ui.dispose();
    root.remove();
  }
});

it("edits the points of a copy of a freeform and of a copy of its slide", () => {
  const curve = createFreeform("curve", [
    { x: 0, y: 0, outgoing: { x: 10000, y: 20000 } },
    { x: 100000, y: 100000 },
  ]);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [curve]));
  const ui = new StandardEditor(document.createElement("div"), {
    deck,
    sdk: createEditorSdk(officeRenderExtension),
    writeClipboard: async () => {},
  });
  try {
    const canvas = ui.canvas,
      clipboard = canvas.clipboard;
    canvas.select(["curve"]);
    clipboard.copySelection();
    expect(clipboard.elementClipboard).toBeTruthy();
    clipboard.pasteElements(clipboard.elementClipboard!);
    const shapes = canvas.editor.drawingDeck().slides[0]!.elements;
    expect(shapes).toHaveLength(2);
    expect(shapes[1]).toMatchObject({ customGeometry: curve.customGeometry });
    clipboard.copySlides();
    expect(clipboard.slideClipboard).toBeTruthy();
    clipboard.pasteSlides(clipboard.slideClipboard!);
    const copy = canvas.editor.drawingDeck().slides[1]!.elements[0]!;
    expect(copy).toMatchObject({ customGeometry: curve.customGeometry });
    canvas.startVertexEditing(copy.id);
    expect(canvas.state.mode).toEqual({ kind: "vertices", elementId: copy.id });
  } finally {
    ui.dispose();
  }
});

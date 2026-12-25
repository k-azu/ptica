// @vitest-environment happy-dom
// What a person reads when a Vega-Lite chart cannot be drawn.

import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { createVegaLite, sampleVegaLiteSpec } from "./index.ts";
import { vegaLiteEditorExtension } from "./ui.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

it("says in the place of a chart why it cannot be drawn and what to do, without the message of the program", async () => {
  Object.defineProperty(document, "fonts", {
    configurable: true,
    value: { ready: Promise.resolve(), status: "loaded", load: async () => [], addEventListener() {}, removeEventListener() {} },
  });
  const broken = { ...sampleVegaLiteSpec, transform: [{ calculate: "datum.", as: "broken" }] };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createVegaLite("chart", createFrame(0, 0, 3000000, 2000000), broken)]));
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(vegaLiteEditorExtension) });
  const notes = () => [...root.querySelectorAll(".pg-empty-note")].map((note) => note.textContent);
  const failed = "仕様の計算式かデータに誤りがあるので、グラフを描けません。「データを編集」で直してください。";
  await vi.waitFor(() => expect(notes()).toEqual([failed]));
  expect(root.querySelector('.pg-canvas .cx-element[data-element-id="chart"]')!.textContent).toBe("グラフを表示できません");
  // A move draws nothing again, so the reason stays. A repaired specification has none.
  const { editor } = ui.canvas;
  editor.transact({
    operations: [{ type: "setElementProps", elementId: "chart", props: { frame: createFrame(4500000, 0, 3000000, 2000000) } }],
  });
  expect(notes()).toEqual([failed]);
  editor.transact({ operations: editor.command("vegaLite.update", { elementId: "chart", spec: sampleVegaLiteSpec }) });
  expect(notes()).toEqual([]);
  ui.canvas.undo();
  await vi.waitFor(() => expect(notes()).toEqual([failed]));
});

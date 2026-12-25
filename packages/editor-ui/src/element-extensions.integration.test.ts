// @vitest-environment happy-dom
import { createChart } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createLine,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

it("calls an element the same for a screen reader from the start and while a text is edited", () => {
  const deck = createEmptyDeck();
  const line = (id: string) => createLine(id, { x: 0, y: 0 }, { x: 1000000, y: 1000000 });
  deck.slides = [
    createSlide("s", [
      createTextBox("text", createFrame(0, 0, 1000000, 1000000), createTextBody([createParagraph([createTextRun("本文")])])),
      line("line"),
      createChart("chart", createFrame(0, 0, 1000000, 1000000), {
        kind: "bar",
        title: "売上",
        categories: ["A"],
        series: [{ name: "x", values: [1], color: { kind: "theme", value: "accent1" } }],
      }),
    ]),
  ];
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  const names = () => [...root.querySelectorAll(".pg-canvas .cx-element")].map((node) => node.getAttribute("aria-label"));
  const opened = ["テキスト、本文、1個目、全部で3個", "線、2個目、全部で3個", "グラフ、売上、3個目、全部で3個"];
  expect(names()).toEqual(opened);
  ui.canvas.startEditing("text");
  expect(names()).toEqual(opened);
  // Others can add a thing meanwhile.
  ui.canvas.editor.transact({
    operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 3, element: line("added") }],
    origin: "external",
  });
  expect(names().at(-1)).toBe("線、4個目、全部で4個");
});

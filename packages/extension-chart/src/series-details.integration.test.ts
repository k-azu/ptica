// @vitest-environment happy-dom
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it } from "vitest";
import { createChart } from "./index.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));

it("keeps each series' details open or closed when two series have the same name", async () => {
  const deck = createEmptyDeck();
  const color = { kind: "theme", value: "accent1" } as const;
  const series = [
    { name: "Sales", values: [1], color },
    { name: "Sales", values: [2], color },
  ];
  deck.slides.push(
    createSlide("s", [
      createChart("c1", createFrame(0, 0, 4000000, 3000000), { kind: "bar", title: "", categories: ["x"], series }),
      createChart("c2", createFrame(0, 3000000, 4000000, 3000000), { kind: "bar", title: "", categories: ["x"], series }),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  const seriesDetails = () =>
    [...root.querySelectorAll<HTMLDetailsElement>(".pg-inspector details")].filter(
      (details) => details.querySelector("summary")?.textContent === "Salesの設定",
    );
  const opened = () => seriesDetails().map((details) => details.open);
  ui.canvas.select(["c1"]);
  await frame();
  expect(opened()).toEqual([false, false]);
  seriesDetails()[0]!.open = true;
  ui.canvas.select(["c2"]);
  await frame();
  expect(opened()).toEqual([true, false]);
});

// @vitest-environment happy-dom
// The extension guide (docs/extensions.md) quotes the files in tests/fixtures/extension-guide. These tests keep each
// quote equal to the file it names, so tsc -p tools checks the guide's code, and run that code as the guide describes.

import { readFileSync } from "node:fs";
import { type CustomElement, createEmptyDeck, createFrame, createSlide, type Deck, points } from "@ptica/core";
import { createEditorSdk } from "@ptica/editor-ui";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { createRenderSdk } from "@ptica/sdk/render";
import { strFromU8, unzipSync } from "fflate";
import { afterEach, expect, it } from "vitest";
import { drawSlide, exportProgress, mountCanvas, mountEditor } from "./fixtures/extension-guide/host.ts";
import { PROGRESS_ID, type ProgressData, progressExtension } from "./fixtures/extension-guide/index.ts";
import { progressEditorExtension } from "./fixtures/extension-guide/ui.ts";

// happy-dom sets import.meta.url to a non-file URL, so read the files from Vitest's working directory, the repository.
const read = (path: string) => readFileSync(`${process.cwd()}/${path}`, "utf8");
const FILES: Record<string, string> = {
  "src/index.ts": "index.ts",
  "src/renderer.ts": "renderer.ts",
  "src/ui.ts": "ui.ts",
  "host.ts": "host.ts",
};
const PACKAGE_ENTRIES: [string, string][] = [
  ['"@acme/ptica-progress/renderer"', '"./renderer.ts"'],
  ['"@acme/ptica-progress/ui"', '"./ui.ts"'],
  ['"@acme/ptica-progress"', '"./index.ts"'],
];

it("quotes every TypeScript block of the guide from the file that its first line names", () => {
  const blocks = [...read("docs/extensions.md").matchAll(/^```ts\n(.*?)^```$/gms)].map((match) => match[1]!);
  expect(blocks.length).toBeGreaterThan(5);
  for (const block of blocks) {
    const [first, ...rest] = block.split("\n");
    const name = /^\/\/ (\S+)$/.exec(first!)?.[1];
    expect(name && FILES[name], `Name a file of the example in the first line of this block:\n${block}`).toBeTruthy();
    const quote = PACKAGE_ENTRIES.reduce((text, [from, to]) => text.replaceAll(from, to), rest.join("\n"));
    expect(read(`tests/fixtures/extension-guide/${FILES[name!]}`), `The block of ${name} differs from the file`).toContain(quote);
  }
});

const data: ProgressData = { label: "Migration", percent: 40, color: "2563EB" };
function deckWithProgress(): Deck {
  const deck = createEmptyDeck();
  const element = progressExtension.model.createElement(PROGRESS_ID, "p1", data, createFrame(914400, 914400, 4572000, 1143000));
  deck.slides.push(createSlide("s1", [element]));
  return deck;
}

let dispose: (() => void) | undefined;
afterEach(() => {
  dispose?.();
  dispose = undefined;
  document.body.replaceChildren();
});

it("writes the progress bar to a PPTX as native shapes and text without a DOM", async () => {
  const xml = strFromU8(unzipSync(await exportProgress())["ppt/slides/slide1.xml"]!);
  expect(xml).toContain("Migration 75%");
  // The bar is 75% of the 4572000 EMU track, in the extension's color.
  expect(xml).toMatch(/<a:ext cx="3429000" cy="1143000"\/>.*<a:srgbClr val="2563EB">/);
});

it("draws the progress bar with the renderer and rejects the bundle without one", () => {
  const slide = drawSlide(deckWithProgress(), "s1");
  expect(slide.element.textContent).toContain("Migration 40%");
  slide.dispose();
  expect(() => createRenderSdk(progressExtension)).toThrow(`No renderer for the custom element ${PROGRESS_ID}@1`);
});

it("registers the progress bar beside the Office extension", () => {
  const sdk = createEditorSdk(officeEditorExtension, progressEditorExtension);
  expect(sdk.ui.map((part) => part.id)).toContain(PROGRESS_ID);
  expect(sdk.canvasOptions().plugins?.map((plugin) => plugin.id)).toContain("acme.progress.keys");
});

it("puts a progress bar on the slide with the toolbar and edits it in the format panel", () => {
  const root = document.createElement("div");
  document.body.append(root);
  const editor = mountEditor(root, deckWithProgress());
  dispose = () => editor.dispose();
  const elements = () => editor.canvas.editor.deck.slides[0]!.elements as CustomElement<ProgressData>[];
  root.querySelector<HTMLButtonElement>('.pg-toolbar [aria-label="そのほか"]')!.click();
  [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].find((item) => item.textContent === "Progress bar")!.click();
  expect(elements()).toHaveLength(1);
  root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
  expect(elements().map((element) => element.data.percent)).toEqual([40, 50]);
  expect(editor.canvas.state.selection).toEqual([elements()[1]!.id]);
  expect(elements()[1]!.frame).toEqual(createFrame(points(320), points(230), points(320), points(80)));

  editor.canvas.select(["p1"]);
  root.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="Edit values"]')!.click();
  // The section of the bar comes first, and its first field has the focus.
  expect(root.querySelector<HTMLElement>(".pg-properties .pg-section")!.dataset.section).toBe("progress");
  expect(document.activeElement).toBe(root.querySelector('input[aria-label="Label"]'));
  const percent = root.querySelector<HTMLInputElement>('input[aria-label="Percent"]')!;
  const change = (value: string) => {
    percent.value = value;
    percent.dispatchEvent(new Event("input", { bubbles: true }));
    percent.dispatchEvent(new Event("change", { bubbles: true }));
  };
  change("");
  expect(elements()[0]!.data).toEqual(data);
  change("80");
  expect(elements()[0]!.data).toEqual({ ...data, percent: 80 });
});

it("changes the selected progress bar with the canvas plugin's keys", () => {
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = mountCanvas(root, deckWithProgress());
  dispose = () => canvas.dispose();
  canvas.select(["p1"]);
  const key = (key: string) =>
    root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key, altKey: true, bubbles: true, cancelable: true }));
  key("ArrowUp");
  key("ArrowUp");
  expect((canvas.editor.deck.slides[0]!.elements[0] as CustomElement<ProgressData>).data.percent).toBe(60);
  canvas.undo();
  expect((canvas.editor.deck.slides[0]!.elements[0] as CustomElement<ProgressData>).data.percent).toBe(50);
});

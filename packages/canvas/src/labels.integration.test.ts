// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  Editor,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas, type SlideCanvasOptions } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

/** Slide s holds an empty title placeholder and a selected table. Returns the text that a person sees. */
function shown(options: Omit<SlideCanvasOptions, "editor"> = {}) {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("title", createFrame(0, 0, 4000000, 1000000), createTextBody([createParagraph([])]), {
        placeholder: { kind: "title" },
      }),
      createTable("t", createFrame(0, 2000000, 2000000, 1000000), 1, 2),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), ...options });
  canvases.push(canvas);
  canvas.select(["t"]);
  const handle = (selector: string) => root.querySelector<HTMLElement>(`.pg-overlay ${selector}`)!;
  return {
    prompt: root.querySelector(".cx-placeholder-prompt")!.textContent!.replace(/\u200b/g, ""),
    resize: handle('[data-handle="table:nw"]').getAttribute("aria-label"),
    border: [handle('[data-table-border="column:0"]').getAttribute("aria-label"), handle('[data-table-border="column:0"]').title],
    move: handle("[data-table-move]").title,
    band: handle(".pg-table-band").title,
  };
}

it("shows the handles and the prompts of empty placeholders in the Japanese of the editor UI", () => {
  expect(shown()).toEqual({
    prompt: "タイトルを入力",
    resize: "表の左上を拡大縮小",
    border: ["1列目の右境界", "1列目の右境界をドラッグして列の幅を変更。ダブルクリックで中身に合わせる"],
    move: "外枠をドラッグして表を移動",
    band: "1列目を選ぶ",
  });
});

it("translates the handles and the prompts of empty placeholders with the host's translate", () => {
  const english: Record<string, string> = {
    タイトルを入力: "Click to add title",
    表の左上を拡大縮小: "Resize the table from the top left",
    "1列目の右境界": "Right border of column 1",
    "1列目の右境界をドラッグして列の幅を変更。ダブルクリックで中身に合わせる": "Drag the right border of column 1 to change its width",
    外枠をドラッグして表を移動: "Drag the edge to move the table",
    "1列目を選ぶ": "Select column 1",
  };
  expect(shown({ translate: (text) => english[text] ?? text })).toEqual({
    prompt: "Click to add title",
    resize: "Resize the table from the top left",
    border: ["Right border of column 1", "Drag the right border of column 1 to change its width"],
    move: "Drag the edge to move the table",
    band: "Select column 1",
  });
});

it("names each resize handle of a shape by where it sits, as it names those of a table", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("r", "rect", createFrame(0, 0, 2000000, 1000000))]));
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck) });
  canvases.push(canvas);
  canvas.select(["r"]);
  const names = [...root.querySelectorAll<HTMLElement>('.pg-overlay [data-handle^="shape:"]')].map((node) => [
    node.dataset.handle,
    node.getAttribute("aria-label"),
  ]);
  expect(names).toEqual([
    ["shape:nw", "図形の左上を拡大縮小"],
    ["shape:n", "図形の上中央を拡大縮小"],
    ["shape:ne", "図形の右上を拡大縮小"],
    ["shape:w", "図形の左中央を拡大縮小"],
    ["shape:e", "図形の右中央を拡大縮小"],
    ["shape:sw", "図形の左下を拡大縮小"],
    ["shape:s", "図形の下中央を拡大縮小"],
    ["shape:se", "図形の右下を拡大縮小"],
  ]);
});

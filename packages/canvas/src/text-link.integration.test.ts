// @vitest-environment happy-dom
// Links of text on the canvas: what opens them, and what a copy keeps of a link to a slide.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  locateElement,
  type TextLink,
} from "@ptica/core/engine";
import { afterEach, expect, it, vi } from "vitest";
import type { SlideCanvasOptions } from "./canvas-api.ts";
import { createDocumentEditor } from "./document-editor.ts";
import { SlideCanvas } from "./slide-canvas.ts";
import { isOpenableUrl } from "./text-link.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases) canvas.dispose();
  canvases.length = 0;
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

const box = (id: string, link?: TextLink) =>
  createTextBox(id, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("次へ", link ? { link } : {})])]));
const linked = (): Deck => ({
  ...createEmptyDeck(),
  slides: [createSlide("one", [box("from", { slideId: "two" })]), createSlide("two", [box("to")])],
});
function setup(deck = linked(), options: Partial<SlideCanvasOptions> = {}) {
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: createDocumentEditor(deck, { document }), ...options });
  canvases.push(canvas);
  const run = () => root.querySelector<HTMLElement>(".pg-canvas :is([data-href], [data-slide-link])");
  const open = () => {
    for (const type of ["pointerdown", "pointerup"])
      run()!.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, ctrlKey: true }));
  };
  const clipboard = (type: string, data = new DataTransfer()) => {
    const target = root.querySelector('[contenteditable="true"]') ?? root.querySelector(".pg-canvas")!;
    target.dispatchEvent(new ClipboardEvent(type, { bubbles: true, cancelable: true, clipboardData: data }));
    return data;
  };
  const link = (id: string) => {
    const element = locateElement(canvas.editor.deck, id)?.element;
    if (element?.type !== "shape") throw new Error(`not a text box: ${id}`);
    return element.text!.paragraphs[0]!.inlines.map((inline) => inline.style.link);
  };
  return { canvas, run, open, clipboard, link };
}

it("goes to the linked slide, also after it moved, and says when it is gone", () => {
  const onMessage = vi.fn();
  const { canvas, run, open } = setup(linked(), { onMessage });
  canvas.execute([{ type: "insertSlide", index: 0, slide: createSlide("new") }]);
  canvas.selectSlide(1);
  run()!.dispatchEvent(new MouseEvent("mouseover", { bubbles: true }));
  expect(run()!.title).toMatch(/^スライド3\n/);
  open();
  expect(canvas.state.slideId).toBe("two");
  canvas.execute([{ type: "deleteSlide", slideId: "two" }]);
  canvas.selectSlide(1);
  open();
  expect(canvas.state.slideId).toBe("one");
  expect(onMessage).toHaveBeenLastCalledWith(
    expect.objectContaining({ text: expect.stringContaining("リンク先のスライドは削除されました") }),
  );
});

it("opens web and mail addresses alone", () => {
  for (const url of ["https://example.com/", "http://example.com", "mailto:a@example.com"]) expect(isOpenableUrl(url), url).toBe(true);
  for (const url of ["javascript:alert(1)", "file:///etc/passwd", "data:text/html,x", "example.com", ""])
    expect(isOpenableUrl(url), url).toBe(false);
});

it("keeps a link to a slide in copies of elements and of text in the same document, and drops it in another", () => {
  const { canvas, clipboard, link } = setup();
  const other = setup({ ...createEmptyDeck(), slides: [createSlide("two", [box("own")])] });
  canvas.select(["from"]);
  const element = clipboard("copy");
  canvas.selectSlide(1);
  clipboard("paste", element);
  expect(link(canvas.state.selection[0]!)).toEqual([{ slideId: "two" }]);
  other.clipboard("paste", element);
  expect(other.link(other.canvas.state.selection[0]!)).toEqual([undefined]);

  canvas.selectSlide(0);
  canvas.startEditing("from");
  canvas.text.setSelection(0, 2);
  const words = clipboard("copy");
  expect(words.getData("text/html")).toContain("次へ");
  canvas.selectSlide(1);
  canvas.startEditing("to");
  canvas.text.setSelection(0, 2);
  clipboard("paste", words);
  expect(link("to")).toEqual([{ slideId: "two" }]);
  other.canvas.startEditing("own");
  other.canvas.text.setSelection(0, 2);
  other.clipboard("paste", words);
  expect(other.link("own")).toEqual([undefined]);
});

it("drops the links of a copy that comes back after another document was opened", () => {
  const { canvas, clipboard, link } = setup();
  canvas.select(["from"]);
  const data = clipboard("copy");
  canvas.setDocument(createDocumentEditor(linked(), { document }), canvas.images.store);
  clipboard("paste", data);
  expect(link(canvas.state.selection[0]!)).toEqual([undefined]);
});

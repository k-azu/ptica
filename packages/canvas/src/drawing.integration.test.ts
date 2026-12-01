// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createShape, Editor } from "@ptica/core";
import { expect, it } from "vitest";
import { type CanvasDrawingContext, SlideCanvas } from "./index.ts";

it("作図の確定は最初のスライドと一緒に元に戻せ、古いツールからの確定は文書を変えない", () => {
  const editor = new Editor(createEmptyDeck());
  const canvas = new SlideCanvas(document.createElement("div"), { editor });
  const shape = createShape("rect", "rect", createFrame(0, 0, 100000, 100000));
  const begin = () => {
    let tool!: CanvasDrawingContext;
    canvas.startDrawing((context) => {
      tool = context;
    }, "図形を作成中");
    return tool;
  };
  try {
    const first = begin(),
      second = begin();
    expect(first.signal.aborted).toBe(true);
    first.finish(shape, "図形の挿入");
    expect(editor.deck.slides).toHaveLength(0);
    second.finish(shape, "図形の挿入");
    expect(second.signal.aborted).toBe(true);
    expect(editor.deck.slides[0]?.elements).toEqual([shape]);
    canvas.undo();
    expect(editor.deck.slides).toHaveLength(0);
    const previous = begin();
    const next = new Editor(createEmptyDeck());
    canvas.setDocument(next, {});
    previous.finish(shape, "図形の挿入");
    expect(next.deck.slides).toHaveLength(0);
    const disposed = begin();
    canvas.dispose();
    expect(disposed.signal.aborted).toBe(true);
  } finally {
    canvas.dispose();
  }
});

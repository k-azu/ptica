// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createShape, createSlide, type ShapeElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

it("黄色いハンドルと数値入力を表示し、変更・リセット・Undoを行える", () => {
  const deck = createEmptyDeck(),
    root = document.createElement("div");
  deck.slides.push(createSlide("s", [createShape("r", "roundRect", createFrame(0, 0, 2000000, 1000000))]));
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  try {
    ui.canvas.select(["r"]);
    expect(root.querySelector('[data-handle="adjust:0"]')).not.toBeNull();
    const field = root.querySelector<HTMLInputElement>('[aria-label="角丸半径(短辺の%)"]')!;
    expect(field.min).toBe("0");
    expect(field.max).toBe("50");
    field.value = "25";
    field.dispatchEvent(new Event("change", { bubbles: true }));
    expect((ui.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).adjustments).toEqual({ adj: 25000 });
    const reset = [...root.querySelectorAll("button")].find((b) => b.textContent === "図形の調整をリセット")!;
    reset.click();
    expect((ui.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).adjustments).toEqual({});
    ui.canvas.undo();
    expect((ui.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).adjustments).toEqual({ adj: 25000 });
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
  } finally {
    ui.dispose();
    root.remove();
  }
});
it("調整がない図形にはハンドル・数値欄を表示しない", () => {
  const deck = createEmptyDeck(),
    root = document.createElement("div");
  deck.slides.push(createSlide("s", [createShape("r", "rect", createFrame(0, 0, 2000000, 1000000))]));
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  try {
    ui.canvas.select(["r"]);
    expect(root.querySelector('[data-handle^="adjust:"]')).toBeNull();
    expect(root.textContent).not.toContain("図形の調整をリセット");
  } finally {
    ui.dispose();
    root.remove();
  }
});

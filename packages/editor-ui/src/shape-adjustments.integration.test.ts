// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createShape, createSlide, type ShapeElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

it("changes the outline by a handle on the slide or a number in the panel, puts it back, and undoes both", async () => {
  const deck = createEmptyDeck(),
    root = document.createElement("div");
  deck.slides.push(createSlide("s", [createShape("r", "roundRect", createFrame(0, 0, 2000000, 1000000))]));
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  try {
    ui.canvas.select(["r"]);
    expect(root.querySelector('[data-handle="adjust:0"]')).not.toBeNull();
    const field = root.querySelector<HTMLInputElement>('.pg-properties [aria-label="角の丸み"]')!;
    const type = (value: string) => {
      field.value = value;
      field.dispatchEvent(new Event("input", { bubbles: true }));
      field.dispatchEvent(new Event("change", { bubbles: true }));
    };
    type("60");
    expect(root.querySelector(".pg-field-problem")!.textContent).toBe("0〜50 % の範囲で入力してください");
    type("25");
    expect((ui.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).adjustments).toEqual({ adj: 25000 });
    await new Promise((resolve) => requestAnimationFrame(resolve));
    const reset = [...root.querySelectorAll("button")].find((b) => b.textContent === "形を元に戻す")!;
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
it("shows neither a handle nor a number for a shape without adjustments", () => {
  const deck = createEmptyDeck(),
    root = document.createElement("div");
  deck.slides.push(createSlide("s", [createShape("r", "rect", createFrame(0, 0, 2000000, 1000000))]));
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  try {
    ui.canvas.select(["r"]);
    expect(root.querySelector('[data-handle^="adjust:"]')).toBeNull();
    expect(root.querySelector('[data-section="shape"]')).toBeNull();
  } finally {
    ui.dispose();
    root.remove();
  }
});

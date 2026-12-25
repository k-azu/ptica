// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createParagraph, createShape, createSlide, createTextBody, createTextRun } from "@ptica/core/engine";
import { expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

it("opens the link at the caret from the menu of the text, beside the item that changes it", () => {
  const deck = createEmptyDeck();
  const text = createTextBody([
    createParagraph([
      createTextRun("前"),
      createTextRun("資料", { link: { url: "https://example.com/" } }),
      createTextRun("と次へ"),
      createTextRun("まとめ", { link: { slideId: "t" } }),
    ]),
  ]);
  deck.slides = [createSlide("s", [createShape("a", "rect", createFrame(0, 0, 5000000, 900000), { text })]), createSlide("t", [])];
  const root = document.body.appendChild(document.createElement("div"));
  const ui = new StandardEditor(root, { deck });
  const open = vi.spyOn(window, "open").mockReturnValue(null);
  const { canvas } = ui;
  canvas.startEditing("a");
  const menu = (caret: number) => {
    canvas.text.setSelection(caret, caret);
    document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "F10", shiftKey: true, bubbles: true, cancelable: true }));
    return [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')];
  };
  const names = (items: HTMLElement[]) => items.map((item) => item.firstChild!.textContent);

  expect(names(menu(0))).not.toContain("リンクを開く");
  const items = menu(2);
  const at = names(items).indexOf("リンクを開く");
  expect(names(items)[at - 1]).toBe("リンク…");
  items[at]!.click();
  expect(open).toHaveBeenCalledWith("https://example.com/", "_blank", "noopener,noreferrer");

  const inSlideLink = menu(8);
  inSlideLink[names(inSlideLink).indexOf("リンクを開く")]!.click();
  expect(canvas.state.slideId).toBe("t");
  ui.dispose();
  root.remove();
});

// Keyboard shortcuts of the slide editing area: starting to type, formats, selection, undo and redo, delete and moves.
// The keys handle the state first, such as a drag, a shown proposal or an adjustment handle.
import { duplicateElements, getTextBody, locateElement, styleAt } from "@ptica/core/engine";
import type { CanvasHost } from "./canvas-host.ts";

/** What the shortcuts use of the canvas. */
export type ShortcutHost = Pick<
  CanvasHost,
  | "editor"
  | "model"
  | "startEditing"
  | "textTargets"
  | "formatText"
  | "select"
  | "editStructure"
  | "undo"
  | "redo"
  | "deleteSelection"
  | "selectSlide"
  | "nudge"
>;

/**
 * Runs a shortcut. Returns true when it handled the key, and the caller then stops the default action and the
 * propagation. When the key starts typing, it stops only the propagation and returns false, so that the first character
 * goes to the native input.
 */
export function handleCanvasShortcut(canvas: ShortcutHost, e: KeyboardEvent, key: string, mod: boolean): boolean {
  const plainKey = !mod && !e.altKey;
  const control = (e.target as Element | null)?.closest?.("button, summary, a");
  const selection = canvas.model.elements.ids;
  if (
    canvas.model.mode.kind !== "text" &&
    !control &&
    selection.length === 1 &&
    ((plainKey && (e.key.length === 1 || key === "Enter" || key === "F2" || key === "Dead" || key === "Process" || e.keyCode === 229)) ||
      (e.getModifierState("AltGraph") && e.key.length === 1))
  ) {
    const element = locateElement(canvas.editor.deck, selection[0]!)?.element;
    if (element?.type === "shape" && element.textBox && element.text && !element.pageNumber) {
      canvas.startEditing(element.id);
      // 最初の文字もネイティブのbeforeinput/IMEへ渡し、既存の入力処理で末尾へ挿入する。
      if (key === "Enter" || key === "F2") e.preventDefault();
      e.stopPropagation();
      return false;
    }
  }
  if (e.isComposing || e.keyCode === 229) return false;
  const step = e.shiftKey ? 10 : 1;
  const arrows: Record<string, [number, number]> = {
    ArrowLeft: [-step, 0],
    ArrowRight: [step, 0],
    ArrowUp: [0, -step],
    ArrowDown: [0, step],
  };
  const slideIndex = canvas.model.slideIndex;
  if (mod && !e.altKey && !e.shiftKey && ["b", "i", "u"].includes(key) && canvas.textTargets().length) {
    const target = canvas.textTargets()[0]!;
    const style = styleAt(getTextBody(canvas.editor.deck, target.elementId, target.cellId, target.textSlot), target.from ?? 0);
    canvas.formatText(
      key === "b"
        ? { bold: !style.bold }
        : key === "i"
          ? { italic: !style.italic }
          : { underline: style.underline === "none" ? "single" : "none" },
    );
  } else if (mod && !e.altKey && !e.shiftKey && key === "a")
    canvas.select(canvas.editor.deck.slides[slideIndex]?.elements.map((el) => el.id) ?? []);
  else if (mod && !e.altKey && !e.shiftKey && key === "d")
    canvas.editStructure(() => duplicateElements(canvas.editor.deck, [...canvas.model.elements.ids]), { label: "要素の複製" });
  else if (mod && !e.altKey && key === "z") {
    if (e.shiftKey) canvas.redo();
    else canvas.undo();
  } else if (mod && !e.altKey && !e.shiftKey && key === "y") canvas.redo();
  else if (plainKey && (key === "Delete" || key === "Backspace")) canvas.deleteSelection();
  else if (plainKey && key === "Escape") canvas.select([]);
  else if (plainKey && key === "PageDown") canvas.selectSlide(slideIndex + 1);
  else if (plainKey && key === "PageUp") canvas.selectSlide(slideIndex - 1);
  else if (plainKey && arrows[key] && selection.length) canvas.nudge(...arrows[key]);
  else return false;
  return true;
}

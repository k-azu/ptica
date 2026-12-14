// スライドの編集領域のキーボードショートカット。入力の開始・書式・選択・Undo/Redo・削除・移動。
// ドラッグ中・プレビュー中・形状の調整などの状態ごとの処理は SlideCanvas が先に済ませる。
import { duplicateElements, getTextBody, locateElement, styleAt } from "@ptica/core/engine";
import type { SlideCanvas } from "./slide-canvas.ts";

/**
 * 公開の操作だけでショートカットを実行する。処理したら true を返し、呼び出し側が既定の動作と伝播を止める。
 * 文字の入力を始めたときは、最初の文字をネイティブの入力へ渡すため、ここで伝播だけを止めて false を返す。
 */
export function handleCanvasShortcut(
  canvas: SlideCanvas,
  e: KeyboardEvent,
  key: string,
  mod: boolean,
  nudge: (dx: number, dy: number) => void,
): boolean {
  const plainKey = !mod && !e.altKey;
  const control = (e.target as Element | null)?.closest?.("button, summary, a");
  const selection = canvas.state.selection;
  if (
    canvas.state.mode.kind !== "text" &&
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
  const slideIndex = canvas.state.slideIndex;
  if (mod && !e.altKey && !e.shiftKey && ["b", "i", "u"].includes(key) && canvas.text.targets().length) {
    const target = canvas.text.targets()[0]!;
    const style = styleAt(getTextBody(canvas.editor.deck, target.elementId, target.cellId, target.textSlot), target.from ?? 0);
    canvas.text.format(
      key === "b"
        ? { bold: !style.bold }
        : key === "i"
          ? { italic: !style.italic }
          : { underline: style.underline === "none" ? "single" : "none" },
    );
  } else if (mod && !e.altKey && !e.shiftKey && key === "a")
    canvas.select(canvas.editor.deck.slides[slideIndex]?.elements.map((el) => el.id) ?? []);
  else if (mod && !e.altKey && !e.shiftKey && key === "d")
    canvas.editStructure(() => duplicateElements(canvas.editor.deck, [...canvas.state.selection]), { label: "要素の複製" });
  else if (mod && !e.altKey && key === "z") {
    if (e.shiftKey) canvas.redo();
    else canvas.undo();
  } else if (mod && !e.altKey && !e.shiftKey && key === "y") canvas.redo();
  else if (plainKey && (key === "Delete" || key === "Backspace")) canvas.deleteSelection();
  else if (plainKey && key === "Escape") canvas.select([]);
  else if (plainKey && key === "PageDown") canvas.selectSlide(slideIndex + 1);
  else if (plainKey && key === "PageUp") canvas.selectSlide(slideIndex - 1);
  else if (plainKey && arrows[key] && selection.length) nudge(...arrows[key]);
  else return false;
  return true;
}

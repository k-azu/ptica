// Keyboard shortcuts of the slide editing area: starting to type, formats, selection, undo and redo, delete and moves.
// The keys handle the state first, such as a drag or an adjustment handle.
import { getTextBody, locateElement, styleAt } from "@ptica/core/engine";
import { neighborCell } from "@ptica/interaction";
import type { CanvasHost } from "./canvas-host.ts";
import { isBare, shownSurface } from "./canvas-state.ts";
import type { COMMAND_NAMES } from "./command-names.ts";
import type { Insertion } from "./insertion.ts";
import { type CanvasKeyName, canvasKeys } from "./key-table.ts";

/** What the shortcuts use of the canvas. */
export type ShortcutHost = Pick<
  CanvasHost,
  | "editor"
  | "model"
  | "takesText"
  | "startEditing"
  | "textTargets"
  | "formatText"
  | "select"
  | "selectCells"
  | "selectedTable"
  | "stepOut"
  | "command"
  | "undo"
  | "redo"
  | "deleteSelection"
  | "showBeside"
  | "nudge"
  | "insertion"
  | "chooseImage"
  | "open"
>;

/** The letters that start a tool. */
const TOOLS: Partial<Record<CanvasKeyName, Insertion>> = {
  insertText: { kind: "text" },
  insertRectangle: { kind: "shape", geometry: "rect" },
  insertEllipse: { kind: "shape", geometry: "ellipse" },
  insertLine: { kind: "line", connector: "straight" },
};

/** The keys that run a command of the menu on the selection. */
const COMMANDS: Partial<Record<CanvasKeyName, keyof typeof COMMAND_NAMES>> = {
  duplicate: "duplicate",
  group: "group",
  ungroup: "ungroup",
  orderFront: "order-front",
  orderForward: "order-forward",
  orderBackward: "order-backward",
  orderBack: "order-back",
};

/**
 * Where a key starts to type: in the selected cell, or in the text of the one thing that is selected. A key of one
 * character has another meaning, such as a tool or a zoom, only while nothing is selected.
 */
export function typingPlace(
  canvas: Pick<CanvasHost, "model" | "takesText">,
  e: KeyboardEvent,
): { elementId: string; cellId?: string } | undefined {
  const { mode, elements, cells } = canvas.model;
  const [elementId] = elements.ids;
  if (mode.kind !== "select" || !elementId || elements.ids.length > 1) return undefined;
  if ((e.target as Element | null)?.closest?.("button, summary, a")) return undefined;
  const character =
    (!e.ctrlKey && !e.metaKey && !e.altKey && (e.key.length === 1 || e.key === "Dead" || e.key === "Process" || e.keyCode === 229)) ||
    (e.getModifierState("AltGraph") && e.key.length === 1);
  if (!character && canvasKeys.find(e) !== "edit") return undefined;
  if (!canvas.takesText(elementId, cells?.focus)) return undefined;
  return { elementId, ...(cells && { cellId: cells.focus }) };
}

/**
 * Runs a shortcut. Returns true when it handled the key, and the caller then stops the default action and the
 * propagation. A key that has nothing to act on is not handled, so that VS Code gets it. When the key starts typing, it
 * stops only the propagation and returns false, so that the first character goes to the native input.
 */
export function handleCanvasShortcut(canvas: ShortcutHost, e: KeyboardEvent): boolean {
  const shortcut = canvasKeys.find(e);
  const selection = canvas.model.elements.ids;
  const place = typingPlace(canvas, e);
  if (place) {
    const { elementId, ...cell } = place;
    // As with a double click, what the host opens comes before a text that is not there yet.
    if (shortcut === "edit" && isBare(locateElement(canvas.editor.deck, elementId)!.element) && canvas.open(elementId)) return true;
    canvas.startEditing(elementId, cell);
    // The native beforeinput or the IME gets the first character too, which text editing inserts at the end.
    if (shortcut === "edit") e.preventDefault();
    e.stopPropagation();
    return false;
  }
  if (
    shortcut === "edit" &&
    canvas.model.mode.kind === "select" &&
    selection.length === 1 &&
    !(e.target as Element | null)?.closest?.("button, summary, a")
  ) {
    const element = locateElement(canvas.editor.deck, selection[0]!)!.element;
    if (element.type === "group") canvas.select([element.children[0]!.id]);
    else if (element.type === "table") {
      const { id } = element.cells.find(({ row, column }) => row === 0 && column === 0)!;
      canvas.selectCells({ tableId: element.id, anchor: id, focus: id });
    } else return canvas.open(element.id);
    return true;
  }
  if (e.isComposing || e.keyCode === 229) return false;
  const step = e.shiftKey ? 10 : 1;
  const arrows: Record<string, [number, number]> = {
    ArrowLeft: [-step, 0],
    ArrowRight: [step, 0],
    ArrowUp: [0, -step],
    ArrowDown: [0, step],
  };
  const { mode } = canvas.model;
  const tool = shortcut && TOOLS[shortcut];
  if (tool || shortcut === "insertImage") {
    if (selection.length || (mode.kind !== "select" && mode.kind !== "place")) return false;
    if (tool) canvas.insertion.place(tool);
    else canvas.chooseImage();
    return true;
  }
  if ((shortcut === "bold" || shortcut === "italic" || shortcut === "underline") && canvas.textTargets().length) {
    const target = canvas.textTargets()[0]!;
    const style = styleAt(getTextBody(canvas.editor.deck, target.elementId, target.cellId, target.textSlot), target.from ?? 0);
    canvas.formatText(
      shortcut === "bold"
        ? { bold: !style.bold }
        : shortcut === "italic"
          ? { italic: !style.italic }
          : { underline: style.underline === "none" ? "single" : "none" },
    );
  } else if (shortcut === "selectAll") canvas.select(shownSurface(canvas.model, canvas.editor.deck)?.elements.map((el) => el.id) ?? []);
  else if (shortcut && COMMANDS[shortcut]) {
    const command = selection.length ? canvas.command(COMMANDS[shortcut]) : undefined;
    if (!command) return false;
    // A command that cannot be used now tells the person why.
    command.run?.();
  }
  // The browser would undo what was typed in a field, so these two stay here also with nothing to undo.
  else if (shortcut === "undo") canvas.undo();
  else if (shortcut === "redo") canvas.redo();
  else if (shortcut === "delete") {
    if (!selection.length) return false;
    canvas.deleteSelection();
  } else if (shortcut === "escape") return canvas.stepOut();
  else if (shortcut === "nextSlide") canvas.showBeside(1);
  else if (shortcut === "previousSlide") canvas.showBeside(-1);
  else if (shortcut === "nudge" && canvas.model.cells) {
    const [dx, dy] = arrows[e.key]!;
    const { tableId, anchor, focus } = canvas.model.cells;
    const next = neighborCell(canvas.selectedTable()!.table, focus, Math.sign(dx), Math.sign(dy));
    // At the edge of the table the key does nothing. The table moves with it once the cell is no longer selected.
    if (next) canvas.selectCells({ tableId, anchor: e.shiftKey ? anchor : next, focus: next });
  } else if (shortcut === "nudge" && selection.length) canvas.nudge(...arrows[e.key]!);
  else return false;
  return true;
}

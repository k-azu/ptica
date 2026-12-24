// The keys of the editing shortcuts. The handlers match them, and the UI shows them in tooltips.

interface ShortcutKey {
  /** The key as KeyboardEvent.key gives it, in lower case for a letter. */
  readonly key: string;
  readonly shift?: true;
  /** Pressed without Ctrl or ⌘. */
  readonly plain?: true;
}

const SHORTCUTS = {
  undo: { key: "z" },
  redo: { key: "z", shift: true },
  // The browser runs these three, as clipboard events.
  cut: { key: "x" },
  copy: { key: "c" },
  paste: { key: "v" },
  copyFormat: { key: "c", shift: true },
  pasteFormat: { key: "v", shift: true },
  duplicate: { key: "d" },
  delete: { key: "Delete", plain: true },
  selectAll: { key: "a" },
  bold: { key: "b" },
  italic: { key: "i" },
  underline: { key: "u" },
  find: { key: "f" },
  replace: { key: "h" },
} as const satisfies Record<string, ShortcutKey>;

/** An editing shortcut of the canvas, for {@link shortcutLabel}. */
export type ShortcutName = keyof typeof SHORTCUTS;

const entries = Object.entries(SHORTCUTS) as [ShortcutName, ShortcutKey][];

/** The shortcut that a key press means, if any. */
export function shortcutOf(event: Pick<KeyboardEvent, "key" | "ctrlKey" | "metaKey" | "altKey" | "shiftKey">): ShortcutName | undefined {
  if (event.altKey) return undefined;
  const key = event.key.length === 1 ? event.key.toLowerCase() : event.key;
  const plain = !event.ctrlKey && !event.metaKey;
  // The other key of each, which no tooltip shows.
  if (plain && key === "Backspace") return "delete";
  if (!plain && !event.shiftKey && key === "y") return "redo";
  // Delete works with Shift too.
  return entries.find(([, own]) => own.key === key && !!own.plain === plain && (plain || !!own.shift === event.shiftKey))?.[0];
}

/** The keys of a shortcut as the person's keyboard names them, such as "Ctrl+Shift+Z", or "⇧⌘Z" on a Mac. */
export function shortcutLabel(name: ShortcutName, platform: string): string {
  const { key, shift, plain }: ShortcutKey = SHORTCUTS[name];
  const letter = key.length === 1 ? key.toUpperCase() : key;
  if (plain) return letter;
  return /^(Mac|iP)/.test(platform) ? `${shift ? "⇧" : ""}⌘${letter}` : `Ctrl+${shift ? "Shift+" : ""}${letter}`;
}

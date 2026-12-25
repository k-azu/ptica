// The keys of the editor's commands. A handler finds the command of a key press in a table, and the tooltips and the
// key list read the same table, so that they cannot name keys that do nothing.

/** One press of a key. */
export interface KeyPress {
  /** KeyboardEvent.key, in lower case for a letter. */
  readonly key: string;
  /** With Ctrl, or ⌘ on a Mac. */
  readonly mod?: true;
  /** With Shift, or "any" when Shift changes nothing. */
  readonly shift?: true | "any";
  /** With Alt, or Option on a Mac. */
  readonly alt?: true;
  /** Another key of the command, which the tooltips and the key list leave out. */
  readonly alias?: true;
}

const NAMES: Record<string, string> = {
  " ": "Space",
  ArrowUp: "↑",
  ArrowDown: "↓",
  ArrowLeft: "←",
  ArrowRight: "→",
  Escape: "Esc",
  "-": "−",
};

/** A key press as the person's keyboard names it, such as "Ctrl+Shift+Z", or "⇧⌘Z" on a Mac. */
export function keyLabel({ key, mod, shift, alt }: KeyPress, platform: string): string {
  const name = NAMES[key] ?? (key.length === 1 ? key.toUpperCase() : key);
  return /^(Mac|iP)/.test(platform)
    ? `${alt ? "⌥" : ""}${shift === true ? "⇧" : ""}${mod ? "⌘" : ""}${name}`
    : `${mod ? "Ctrl+" : ""}${alt ? "Alt+" : ""}${shift === true ? "Shift+" : ""}${name}`;
}

export class KeyTable<Name extends string = string> {
  readonly #entries: readonly (readonly [Name, readonly KeyPress[]])[];

  constructor(keys: Readonly<Record<Name, readonly KeyPress[]>>) {
    this.#entries = Object.entries(keys) as [Name, readonly KeyPress[]][];
  }

  /** The command of a key press. */
  find(event: Pick<KeyboardEvent, "key" | "ctrlKey" | "metaKey" | "altKey" | "shiftKey">): Name | undefined {
    const pressed = event.key.length === 1 ? event.key.toLowerCase() : event.key;
    const withMod = event.ctrlKey || event.metaKey;
    const matches = ({ key, mod, shift, alt }: KeyPress) =>
      key === pressed && !!mod === withMod && !!alt === event.altKey && (shift === "any" || !!shift === event.shiftKey);
    return this.#entries.find(([, presses]) => presses.some(matches))?.[0];
  }

  /** The keys to show a person of the commands, in their order. Without names, those of the whole table. */
  presses(...names: Name[]): KeyPress[] {
    const shown = names.length ? names : this.#entries.map(([name]) => name);
    return shown.flatMap((name) => this.#entries.find(([own]) => own === name)![1].filter(({ alias }) => !alias));
  }

  /** The first key of a command, for a tooltip. */
  label(name: Name, platform: string): string {
    return keyLabel(this.presses(name)[0]!, platform);
  }
}

const mod = (key: string): KeyPress => ({ key, mod: true });
const modShift = (key: string): KeyPress => ({ key, mod: true, shift: true });
const plain = (key: string): KeyPress => ({ key, shift: "any" });

const CANVAS_KEYS = {
  undo: [mod("z")],
  redo: [modShift("z"), { ...mod("y"), alias: true }],
  // The browser runs these three, as clipboard events.
  cut: [mod("x")],
  copy: [mod("c")],
  paste: [mod("v")],
  copyFormat: [modShift("c")],
  pasteFormat: [modShift("v")],
  duplicate: [mod("d")],
  delete: [plain("Delete"), { ...plain("Backspace"), alias: true }],
  selectAll: [mod("a")],
  group: [mod("g")],
  ungroup: [modShift("g")],
  orderForward: [mod("]")],
  orderBackward: [mod("[")],
  // With Shift, the key that prints ] gives } on most keyboards.
  orderFront: [modShift("]"), { ...modShift("}"), alias: true }],
  orderBack: [modShift("["), { ...modShift("{"), alias: true }],
  bold: [mod("b")],
  italic: [mod("i")],
  underline: [mod("u")],
  largerText: [modShift(">")],
  smallerText: [modShift("<")],
  find: [mod("f")],
  replace: [mod("h")],
  edit: [plain("Enter"), { key: "F2" }],
  adjustShape: [{ key: "F2", shift: true }],
  nudge: [plain("ArrowUp"), plain("ArrowDown"), plain("ArrowLeft"), plain("ArrowRight")],
  escape: [plain("Escape")],
  objectMenu: [
    { key: "F10", shift: true },
    { ...plain("ContextMenu"), alias: true },
  ],
  // From one element of the slide, table cell or adjustment handle to another.
  next: [{ key: "Tab" }],
  previous: [{ key: "Tab", shift: true }],
  previousSlide: [plain("PageUp")],
  nextSlide: [plain("PageDown")],
  // These start a tool while nothing is selected.
  insertText: [{ key: "t" }],
  insertRectangle: [{ key: "r" }],
  insertEllipse: [{ key: "o" }],
  insertLine: [{ key: "l" }],
  insertImage: [{ key: "i" }],
  pan: [{ key: " " }],
} as const satisfies Record<string, readonly KeyPress[]>;

/** A command of the canvas that has a key. */
export type CanvasKeyName = keyof typeof CANVAS_KEYS;

/** The keys on the canvas. While text is being edited, `textKeys` come first. */
export const canvasKeys = new KeyTable<CanvasKeyName>(CANVAS_KEYS);

/**
 * Whether a key that a window over the slide has no use for goes on to the editor and to the application around it: one
 * with Ctrl or Alt, or a function key that the slide does not use. The slide would take any other for what is selected.
 */
export const passesOn = (event: KeyboardEvent): boolean =>
  event.ctrlKey || event.metaKey || event.altKey || (/^F\d+$/.test(event.key) && !canvasKeys.find(event));

const TEXT_KEYS = {
  bold: CANVAS_KEYS.bold,
  italic: CANVAS_KEYS.italic,
  underline: CANVAS_KEYS.underline,
  undo: CANVAS_KEYS.undo,
  redo: CANVAS_KEYS.redo,
  indent: [{ key: "Tab" }],
  outdent: [{ key: "Tab", shift: true }],
  // In a table cell too, where Tab goes to the next cell.
  levelDown: [mod("]")],
  levelUp: [mod("[")],
  link: [mod("k")],
  // The browser runs this one, unless a format was copied.
  pastePlain: [modShift("v")],
  finish: [plain("Escape")],
} as const satisfies Record<string, readonly KeyPress[]>;

/** The keys in text that is being edited. */
export const textKeys = new KeyTable<keyof typeof TEXT_KEYS>(TEXT_KEYS);

/** The keys while a person puts a new thing on the slide. */
export const placingKeys = new KeyTable({
  middle: [{ key: "Enter" }],
  cancel: [plain("Escape")],
});

/** The keys while a person crops an image or edits the points of a freeform. */
export const shapingKeys = new KeyTable({
  addPoint: [{ key: " " }],
  finish: [{ key: "Enter" }],
  cancel: [plain("Escape")],
});

/** The keys in the search box. */
export const findKeys = new KeyTable({
  next: [{ key: "Enter" }],
  previous: [{ key: "Enter", shift: true }],
  close: [plain("Escape")],
});

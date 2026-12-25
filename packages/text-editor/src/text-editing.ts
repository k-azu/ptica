// Edits the text of a shape with contenteditable. The document in Core is the source of truth, and the DOM only shows it.
//
// - Ordinary input (beforeinput), paste and cut are stopped and turned into operations for the Editor. The host draws the
//   text again: on each notification of the Editor, it passes the change to documentChanged, renders the slide and calls
//   attach again
// - During IME composition, beforeinput cannot be stopped (insertCompositionText cannot be cancelled), so the browser
//   changes the DOM. On compositionend, the committed text replaces the range where the composition started
// - During composition and right after the commit, the host does not draw the DOM again (busy). Drawing it would break
//   the state of the IME
import {
  type ChangeEvent,
  changeListLevel,
  type Editor,
  extractText,
  getTextBody,
  insertLineBreak,
  locateElement,
  type Operation,
  OperationError,
  type Paragraph,
  replaceTextRange,
  setParagraphStyle,
  setTextStyle,
  slideTheme,
  type TextStyle,
  type TextStylePatch,
  type TransactionInput,
  type TransactionResult,
  textLength,
  validateOperations,
} from "@ptica/core/app-api";
import {
  applyStylePatch,
  fragmentLength,
  isVerticalText,
  mapTextPosition,
  paragraphLength,
  resolvePosition,
  styleAt,
} from "@ptica/core/engine";
import { refreshTextLayout } from "@ptica/renderer/adapter";
import { domFromTextPosition, isAvoidedPosition, markComposing, prepareTextForEditing, textPositionFromDom } from "@ptica/renderer/engine";
import { clipboardText, hasWords, parseClipboardHtml, serializeClipboardHtml } from "./clipboard-html.ts";

/** 選択範囲（テキストの位置）。anchor は選択を始めた側、focus はカーソルの側。 */
interface TextSelection {
  anchor: number;
  focus: number;
}

/** The names that the history gives the changes of text editing, in the language of the UI. */
export interface TextEditingLabels {
  /** Typing, deleting, pasting or cutting text. */
  readonly typing: string;
  /** Changing the character format. */
  readonly textFormat: string;
  /** Changing the paragraph format. */
  readonly paragraphFormat: string;
  /** Moving paragraphs to another list level with Tab. */
  readonly listLevel: string;
}

/** A command of the text being edited that has a key. */
export type TextEditingKey =
  | "bold"
  | "italic"
  | "underline"
  | "undo"
  | "redo"
  | "indent"
  | "outdent"
  | "levelDown"
  | "levelUp"
  | "link"
  | "pastePlain"
  | "finish";

interface TextEditingOptions {
  editor: Editor;
  labels: TextEditingLabels;
  /** The command of a key press, from the keys that the host shows a person. */
  keyOf(event: KeyboardEvent): TextEditingKey | undefined;
  elementId: string;
  cellId?: string;
  textSlot?: string;
  /** Names the document for the clipboard (see serializeClipboardHtml). */
  documentKey?: string;
  selection?: TextSelection;
  /** 変換中・確定の直後で描き直しを待ってもらっていたのを、描き直してよくなったときに呼ぶ。 */
  onSettled?: () => void;
  /** Esc で編集を終えるときに呼ぶ。 */
  onExit?: () => void;
  onSelectionChange?: () => void;
}

/** IME の変換に伴う入力。ブラウザに任せ、確定時にまとめて反映する。 */
const COMPOSITION_INPUT = new Set(["insertCompositionText", "deleteCompositionText", "insertFromComposition"]);
const GRAPHEMES = new Intl.Segmenter("und", { granularity: "grapheme" });

/** The mergeKey of what a person types into a text, which is one step of undo. */
export const typingKey = (elementId: string, cellId = "", textSlot = ""): string => mergeKeyOf("typing", elementId, cellId, textSlot);
const mergeKeyOf = (merge: string, ...target: readonly string[]): string => [merge, ...target].join(":");

export class TextEditing {
  readonly elementId: string;
  readonly cellId: string | undefined;
  readonly textSlot: string | undefined;
  selection: TextSelection;
  readonly #editor: Editor;
  readonly #options: TextEditingOptions;
  #root: HTMLElement | null = null;
  /** 変換を始めたときに置き換える範囲。 */
  #composition: { from: number; to: number } | null = null;
  #settling = false;
  #settleTimer: ReturnType<typeof setTimeout> | null = null;
  #typingStyle: TextStylePatch = {};
  #typingAt: number | null = null;
  /** The version of this editing's last change, until its notification arrives. */
  #ownVersion: number | null = null;

  constructor(options: TextEditingOptions) {
    this.#editor = options.editor;
    this.#options = options;
    this.elementId = options.elementId;
    this.cellId = options.cellId;
    this.textSlot = options.textSlot;
    this.selection = options.selection ?? { anchor: 0, focus: 0 };
  }

  /** カーソルに指定した書式は次の入力にだけ使い、確定した入力と一緒にUndoする。 */
  get currentStyle(): TextStyle {
    this.#clampSelection();
    if (this.selection.anchor !== this.selection.focus || this.#typingAt !== this.selection.focus) this.#typingStyle = {};
    const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    const from = Math.min(this.selection.anchor, this.selection.focus),
      to = Math.max(this.selection.anchor, this.selection.focus);
    const base = from === to ? styleAt(body, from) : (extractText(body, from, to)[0]!.inlines[0]?.style ?? styleAt(body, from));
    return applyStylePatch(base, this.#typingStyle);
  }

  /** Formats the selected text, or at a caret what is typed there next. The focus stays where it is. */
  format(style: TextStylePatch): void {
    if (this.busy) return;
    const from = Math.min(this.selection.anchor, this.selection.focus),
      to = Math.max(this.selection.anchor, this.selection.focus);
    const invalid = validateOperations([{ type: "formatText", elementId: this.elementId, from, to, style }]);
    if (invalid.length) throw new OperationError("invalid-style", invalid.map((d) => d.message).join(" / "));
    if (from === to) {
      const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
      if (body.paragraphs.length === 1 && body.paragraphs[0]!.inlines.every((i) => i.type === "text" && !i.text)) {
        // 空段落の書式は高さと次の入力の基準になるため、入力を待たずに文書へ保存する。
        this.#typingStyle = {};
        this.#transact({
          operations: setTextStyle(
            this.#editor.deck,
            {
              elementId: this.elementId,
              ...(this.cellId ? { cellId: this.cellId } : {}),
              ...(this.textSlot ? { textSlot: this.textSlot } : {}),
            },
            style,
          ),
          label: this.#options.labels.textFormat,
          origin: "user",
        });
        this.#options.onSelectionChange?.();
        return;
      }
      if (this.#typingAt !== from) this.#typingStyle = {};
      this.#typingStyle = {
        ...this.#typingStyle,
        ...style,
        ...(style.fonts ? { fonts: { ...this.#typingStyle.fonts, ...style.fonts } } : {}),
      };
      this.#typingAt = from;
      this.#options.onSelectionChange?.();
      return;
    }
    this.#transact({
      operations: setTextStyle(
        this.#editor.deck,
        {
          elementId: this.elementId,
          ...(this.cellId ? { cellId: this.cellId } : {}),
          ...(this.textSlot ? { textSlot: this.textSlot } : {}),
          from,
          to,
        },
        style,
      ),
      label: this.#options.labels.textFormat,
      origin: "user",
    });
  }

  formatParagraph(props: Partial<Omit<Paragraph, "inlines" | "endStyle">>): void {
    if (this.busy) return;
    this.#transact({
      operations: setParagraphStyle(
        this.#editor.deck,
        {
          elementId: this.elementId,
          ...(this.cellId ? { cellId: this.cellId } : {}),
          ...(this.textSlot ? { textSlot: this.textSlot } : {}),
          from: Math.min(this.selection.anchor, this.selection.focus),
          to: Math.max(this.selection.anchor, this.selection.focus),
        },
        props,
      ),
      label: this.#options.labels.paragraphFormat,
      origin: "user",
    });
  }

  /**
   * Moves the selected paragraphs of a list to another level. Returns false when they are in none. With `atStart`, as for
   * Tab, which is a character elsewhere, the caret must be at the start of a paragraph.
   */
  #changeLevel(direction: -1 | 1, atStart: boolean): boolean {
    if (this.busy) return false;
    this.selection = this.#readSelection() ?? this.selection;
    const { anchor, focus } = this.selection;
    const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    const from = Math.min(anchor, focus),
      to = Math.max(anchor, focus);
    const start = resolvePosition(body, from);
    if (atStart && from === to && start.offset !== 0) return false;
    const target = {
      elementId: this.elementId,
      ...(this.cellId ? { cellId: this.cellId } : {}),
      ...(this.textSlot ? { textSlot: this.textSlot } : {}),
      from,
      to,
    };
    const hasList = setParagraphStyle(this.#editor.deck, target, {}).some(
      (op) => op.type === "setParagraphProps" && body.paragraphs[op.index]!.bullet.kind !== "none",
    );
    if (!hasList) return false;
    const operations = changeListLevel(this.#editor.deck, target, direction);
    if (operations.length) {
      this.#typingStyle = {};
      this.#typingAt = null;
      this.#transact({ operations, label: this.#options.labels.listLevel, origin: "user" });
    }
    return true;
  }

  /** true の間は、編集中のテキストの DOM を描き直さない。 */
  get busy(): boolean {
    return this.#composition !== null || this.#settling;
  }

  get composing(): boolean {
    return this.#composition !== null;
  }

  /**
   * Moves the selection with a change made elsewhere, such as a patch from another view or an accepted proposal, so that
   * the caret stays on the same character. The host calls this with each change event of the Editor, before it draws
   * the text again and calls attach.
   *
   * The changes this editing makes keep the selection it sets, and so do undo and redo: the selection stays where the
   * editing left it, as far as the text reaches. A caret moves after text inserted at it, as a proposal goes after a
   * concurrent insertion at the same position. A selection does not take in text inserted at its ends.
   */
  documentChanged(event: ChangeEvent): void {
    if (event.version === this.#ownVersion) {
      this.#ownVersion = null;
      return;
    }
    if (event.kind !== "transact") return;
    let moved = false;
    for (const op of event.operations) {
      if (op.type !== "replaceText" || op.elementId !== this.elementId || op.cellId !== this.cellId || op.textSlot !== this.textSlot)
        continue;
      moved = true;
      const change = { from: op.from, to: op.to, length: fragmentLength(op.paragraphs) };
      const { anchor, focus } = this.selection;
      const [start, end] = mapRange(Math.min(anchor, focus), Math.max(anchor, focus), change);
      this.selection = anchor <= focus ? { anchor: start, focus: end } : { anchor: end, focus: start };
      if (this.#composition) {
        const [from, to] = mapRange(this.#composition.from, this.#composition.to, change);
        this.#composition = { from, to };
      }
      if (this.#typingAt !== null) this.#typingAt = mapTextPosition(this.#typingAt, change, 1);
    }
    if (moved) this.#alignToCharacters();
  }

  /**
   * A replacement can leave a position inside a character it brought, such as between the halves of an emoji, where no
   * text can go. Move each position to the edge of that grapheme cluster: a caret after it, and a selection or the range
   * of a composition around it.
   */
  #alignToCharacters(): void {
    const text = this.#plainText();
    const edge = (pos: number, dir: -1 | 1) => {
      const cluster = pos > 0 && pos < text.length ? GRAPHEMES.segment(text).containing(pos) : undefined;
      if (!cluster || cluster.index === pos) return pos;
      return dir < 0 ? cluster.index : cluster.index + cluster.segment.length;
    };
    const { anchor, focus } = this.selection;
    if (anchor === focus) {
      const caret = edge(anchor, 1);
      this.selection = { anchor: caret, focus: caret };
    } else {
      const start = edge(Math.min(anchor, focus), -1),
        end = edge(Math.max(anchor, focus), 1);
      this.selection = anchor <= focus ? { anchor: start, focus: end } : { anchor: end, focus: start };
    }
    if (this.#composition) this.#composition = { from: edge(this.#composition.from, -1), to: edge(this.#composition.to, 1) };
    if (this.#typingAt !== null) this.#typingAt = edge(this.#typingAt, 1);
  }

  #clampSelection(): void {
    const length = textLength(getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot));
    this.selection = { anchor: Math.min(this.selection.anchor, length), focus: Math.min(this.selection.focus, length) };
  }

  /**
   * What the text has of the keyboard: the focus, or only the selection that a browser goes on to show while a button has
   * the focus. Drawing the text again takes both away, so read it before that and pass it to attach.
   */
  get held(): "focus" | "selection" | undefined {
    if (!this.#root) return undefined;
    if (this.#root.ownerDocument.activeElement === this.#root) return "focus";
    return this.#readSelection() ? "selection" : undefined;
  }

  /**
   * Makes a text box the renderer drew editable, and gives back to the text what it held. Call it again each time the text
   * is drawn. The text takes nothing that it did not hold, so that a person who works beside it stays there.
   */
  attach(root: HTMLElement, held?: TextEditing["held"]): void {
    this.#clampSelection();
    if (this.#root !== root) {
      this.detach();
      this.#root = root;
      root.contentEditable = "true";
      root.spellcheck = false;
      root.addEventListener("beforeinput", this.#onBeforeInput);
      root.addEventListener("paste", this.#onClipboard);
      root.addEventListener("cut", this.#onClipboard);
      root.addEventListener("copy", this.#onClipboard);
      root.addEventListener("compositionstart", this.#onCompositionStart);
      root.addEventListener("compositionend", this.#onCompositionEnd);
      root.addEventListener("keydown", this.#onKeyDown);
      root.ownerDocument.addEventListener("selectionchange", this.#onSelectionChange);
    }
    prepareTextForEditing(root);
    refreshTextLayout(root);
    if (held === "focus") this.focus();
    else if (held === "selection") {
      // Chromium moves the focus into editable text along with the selection.
      root.contentEditable = "false";
      this.#restoreSelection();
      root.contentEditable = "true";
    }
  }

  /** Gives the text the focus and shows the selection in it. */
  focus(): void {
    if (!this.#root) return;
    this.#clampSelection();
    this.#root.focus({ preventScroll: true });
    this.#restoreSelection();
  }

  /** The text between two positions, as the page has it now. */
  drawnRange(from: number, to: number): Range | undefined {
    const root = this.#root;
    if (!root) return undefined;
    const range = root.ownerDocument.createRange();
    const start = domFromTextPosition(root, from),
      end = domFromTextPosition(root, to);
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    return range;
  }

  /** Where the caret, or the end of the selection that moves, is on the screen. */
  get caretBox(): DOMRect | undefined {
    const { focus } = this.selection;
    const range = this.drawnRange(focus, focus);
    if (!range) return undefined;
    const node = range.startContainer;
    const box = range.getBoundingClientRect();
    if (box.width || box.height) return box;
    // An empty line has no character that a range could measure.
    return (node.nodeType === 1 ? (node as Element) : node.parentElement!).getBoundingClientRect();
  }

  /** 画面上の点に最も近い位置にカーソルを置く（ダブルクリックで編集を始めたときなど）。 */
  placeCaretAt(clientX: number, clientY: number): void {
    const root = this.#root;
    if (!root) return;
    const doc = root.ownerDocument;
    const caret = doc.caretPositionFromPoint?.(clientX, clientY);
    const node = caret?.offsetNode;
    if (!node || !root.contains(node)) return;
    const pos = textPositionFromDom(root, node, caret.offset);
    this.selection = { anchor: pos, focus: pos };
    this.#restoreSelection();
  }

  detach(): void {
    if (this.#settleTimer !== null) {
      clearTimeout(this.#settleTimer);
      this.#settleTimer = null;
    }
    this.#settling = false;
    this.#composition = null;
    const root = this.#root;
    if (!root) return;
    root.removeEventListener("beforeinput", this.#onBeforeInput);
    root.removeEventListener("paste", this.#onClipboard);
    root.removeEventListener("cut", this.#onClipboard);
    root.removeEventListener("copy", this.#onClipboard);
    root.removeEventListener("compositionstart", this.#onCompositionStart);
    root.removeEventListener("compositionend", this.#onCompositionEnd);
    root.removeEventListener("keydown", this.#onKeyDown);
    root.ownerDocument.removeEventListener("selectionchange", this.#onSelectionChange);
    root.contentEditable = "false";
    markComposing(root, false);
    this.#root = null;
  }

  // -------------------------------------------------------------------------

  #onClipboard = (event: ClipboardEvent): void => {
    if (event.defaultPrevented || this.busy) return;
    const data = event.clipboardData;
    if (!data) return;
    // execCommand from the host of VS Code brings no beforeinput, so the document changes here, before the DOM does.
    if (event.type === "paste") {
      const content = { html: data.getData("text/html"), text: data.getData("text/plain") };
      // An image that comes with words in HTML shows the same, as from a spreadsheet. SlideCanvas takes one that comes alone.
      if (!hasWords(this.#paragraphs(content.html)) && (data.files.length || !content.text)) return;
      event.preventDefault();
      event.stopPropagation();
      this.paste(content);
      return;
    }
    const { from, to } = this.range;
    event.preventDefault();
    event.stopPropagation();
    if (from === to) return;
    const paragraphs = extractText(getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot), from, to);
    data.setData("text/plain", clipboardText(paragraphs));
    data.setData(
      "text/html",
      serializeClipboardHtml(
        paragraphs,
        slideTheme(this.#editor.deck, locateElement(this.#editor.deck, this.elementId)!.surface),
        this.#options.documentKey,
      ),
    );
    if (event.type === "cut") this.#replace(from, to, "");
  };

  #paragraphs(html: string): Paragraph[] {
    return parseClipboardHtml(this.#root!.ownerDocument, html, this.currentStyle, this.#options.documentKey);
  }

  /** The selected range as the page has it now, which it tells `selection` a little later. */
  get range(): { from: number; to: number } {
    const { anchor, focus } = this.#readSelection() ?? this.selection;
    return { from: Math.min(anchor, focus), to: Math.max(anchor, focus) };
  }

  /** Puts text from elsewhere in place of the selected text, with the format that its HTML has. */
  paste({ html = "", text }: { html?: string; text: string }): void {
    if (!this.#root || this.busy) return;
    const { from, to } = this.range;
    const paragraphs = this.#paragraphs(html);
    if (!hasWords(paragraphs)) {
      if (text) this.#replace(from, to, text);
      return;
    }
    const target = {
      elementId: this.elementId,
      ...(this.cellId ? { cellId: this.cellId } : {}),
      ...(this.textSlot ? { textSlot: this.textSlot } : {}),
    };
    const operations: Operation[] = [{ type: "replaceText", ...target, from, to, paragraphs }];
    const position = resolvePosition(getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot), from);
    if (position.offset === 0) {
      const { inlines: _, endStyle: __, ...props } = paragraphs[0]!;
      operations.push({ type: "setParagraphProps", ...target, index: position.index, props });
    }
    this.#typingStyle = {};
    this.#apply(operations, from + clipboardText(paragraphs).length);
  }

  #onBeforeInput = (e: InputEvent): void => {
    if (e.isComposing || COMPOSITION_INPUT.has(e.inputType)) return;
    e.preventDefault();
    if (e.inputType === "historyUndo") return void this.#editor.undo();
    if (e.inputType === "historyRedo") return void this.#editor.redo();
    const toggles: Record<string, TextStylePatch> = {
      formatBold: { bold: !this.currentStyle.bold },
      formatItalic: { italic: !this.currentStyle.italic },
      formatUnderline: { underline: this.currentStyle.underline === "none" ? "single" : "none" },
    };
    if (toggles[e.inputType]) return void this.format(toggles[e.inputType]!);
    const [from, to] = this.#targetRange(e);
    switch (e.inputType) {
      case "insertText":
      case "insertReplacementText":
      case "insertFromPaste":
      case "insertFromDrop": {
        const text = e.data ?? e.dataTransfer?.getData("text/plain") ?? "";
        if (e.inputType === "insertText" && text === " " && this.#autoBullet(from, to)) return;
        this.#replace(from, to, text, e.inputType === "insertText" ? "typing" : undefined);
        return;
      }
      case "insertParagraph":
        if (from === to && this.#exitBullet(from, true)) return;
        this.#replace(from, to, "\n", "typing");
        return;
      case "insertLineBreak":
        this.#replace(from, to, "\n", "typing", true);
        return;
      default:
        // 削除（deleteContentBackward・deleteWordBackward・deleteByCut など）は、ブラウザが示す範囲を消す。
        if (e.inputType.startsWith("delete")) this.#replace(from, to, "", "delete");
    }
  };

  #onCompositionStart = (): void => {
    if (this.#root) markComposing(this.#root, true);
    const { anchor, focus } = this.#readSelection() ?? this.selection;
    this.#composition = { from: Math.min(anchor, focus), to: Math.max(anchor, focus) };
  };

  #targetBody(): ReturnType<typeof getTextBody> | undefined {
    try {
      return getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    } catch {
      return undefined;
    }
  }

  #onCompositionEnd = (e: CompositionEvent): void => {
    if (this.#root) markComposing(this.#root, false);
    const range = this.#composition;
    this.#composition = null;
    if (!range) return;
    // The browser has inserted the committed text into the DOM. Mirror it into the document, and wait until the
    // event turn finishes before redrawing (Safari continues input handling after compositionend).
    if (this.#settleTimer !== null) {
      clearTimeout(this.#settleTimer);
      this.#settleTimer = null;
    }
    this.#settling = true;
    try {
      const body = this.#targetBody();
      if (body) {
        const max = textLength(body);
        const from = Math.max(0, Math.min(range.from, max));
        const to = Math.max(from, Math.min(range.to, max));
        this.#replace(from, to, e.data ?? "", "typing");
      }
    } finally {
      if (this.#root === null) {
        this.#settling = false;
      } else {
        this.#settleTimer = setTimeout(() => {
          this.#settleTimer = null;
          this.#settling = false;
          this.#options.onSettled?.();
        }, 0);
      }
    }
  };

  #onKeyDown = (e: KeyboardEvent): void => {
    // 変換中のキー（Esc での取り消しなど）は IME のもの。
    if (e.isComposing || e.keyCode === 229) return;
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key.length === 1 ? e.key.toLowerCase() : e.key;
    const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    const backward = isVerticalText(body) ? (body.vertical === "vert270" ? "ArrowDown" : "ArrowUp") : "ArrowLeft";
    const forward = isVerticalText(body) ? (body.vertical === "vert270" ? "ArrowUp" : "ArrowDown") : "ArrowRight";
    // ブラウザの Undo の履歴は空なので（入力はすべて止めている）、Editor の Undo を直接呼ぶ。
    const command = this.#options.keyOf(e);
    if ((command === "indent" || command === "outdent") && this.#changeLevel(command === "outdent" ? -1 : 1, true)) {
      e.preventDefault();
    } else if (command === "levelDown" || command === "levelUp") {
      e.preventDefault();
      this.#changeLevel(command === "levelUp" ? -1 : 1, false);
    } else if (command === "indent" && !this.busy) {
      e.preventDefault();
      if (!this.busy) {
        this.selection = this.#readSelection() ?? this.selection;
        this.#replace(Math.min(this.selection.anchor, this.selection.focus), Math.max(this.selection.anchor, this.selection.focus), "\t");
      }
    } else if (command === "bold" || command === "italic" || command === "underline") {
      e.preventDefault();
      // Ctrl+A直後などはselectionchangeの通知を待たず、現在のDOM選択へ書式を適用する。
      this.selection = this.#readSelection() ?? this.selection;
      this.format(
        command === "bold"
          ? { bold: !this.currentStyle.bold }
          : command === "italic"
            ? { italic: !this.currentStyle.italic }
            : { underline: this.currentStyle.underline === "none" ? "single" : "none" },
      );
    } else if (command === "undo" || command === "redo") {
      e.preventDefault();
      if (command === "redo") this.#editor.redo();
      else this.#editor.undo();
    } else if (command === "finish") {
      e.preventDefault();
      this.#options.onExit?.();
    } else if (!mod && !e.altKey && (key === backward || key === forward)) {
      // 句読点のぶら下げ（編集できない要素）の前後でブラウザのカーソル移動が止まるので、文書の位置で動かす。
      e.preventDefault();
      this.#moveCaret(key === backward ? -1 : 1, e.shiftKey);
    } else if (!mod && !e.altKey && (key === "Backspace" || key === "Delete")) {
      // 編集できない要素の手前・直後では、ブラウザが削除の入力を出さないことがあるので、文書の位置で消す。
      // 単語単位の削除（Ctrl+Backspace など）はブラウザに任せる（beforeinput の deleteWord* で扱う）。
      e.preventDefault();
      if (!this.busy) this.selection = this.#readSelection() ?? this.selection;
      const { anchor, focus } = this.selection;
      if (key === "Backspace" && anchor === focus && this.#exitBullet(focus, false)) {
        e.stopPropagation();
        return;
      }
      const [from, to] =
        anchor !== focus ? [Math.min(anchor, focus), Math.max(anchor, focus)] : this.#charRange(focus, key === "Backspace" ? -1 : 1);
      this.#replace(from, to, "", "delete");
    }
    if (e.defaultPrevented) e.stopPropagation();
  };

  /**
   * The range of one user-perceived character from pos in the direction dir: a grapheme cluster, so that an emoji sequence,
   * a flag, a character with its variation selector (such as an IVS) or a base with combining marks moves and deletes whole.
   */
  #charRange(pos: number, dir: -1 | 1): [number, number] {
    const text = this.#plainText();
    if (dir < 0) {
      if (pos <= 0) return [0, 0];
      return [GRAPHEMES.segment(text).containing(pos - 1)?.index ?? pos - 1, pos];
    }
    if (pos >= text.length) return [pos, pos];
    const cluster = GRAPHEMES.segment(text).containing(pos);
    return [pos, cluster ? cluster.index + cluster.segment.length : pos + 1];
  }

  #moveCaret(dir: -1 | 1, extend: boolean): void {
    if (!this.busy) this.selection = this.#readSelection() ?? this.selection;
    const { anchor, focus } = this.selection;
    let next: number;
    if (!extend && anchor !== focus) next = dir < 0 ? Math.min(anchor, focus) : Math.max(anchor, focus);
    else {
      const [from, to] = this.#charRange(focus, dir);
      next = dir < 0 ? from : to;
    }
    this.#typingStyle = {};
    this.#typingAt = null;
    this.selection = { anchor: extend ? anchor : next, focus: next };
    this.#options.onSelectionChange?.();
    this.#restoreSelection();
  }

  /** テキストの位置と同じ並びの文字列（段落の区切りと改行は "\n"）。 */
  #plainText(): string {
    const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    return (body?.paragraphs ?? []).map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");
  }

  #onSelectionChange = (): void => {
    // 確定直後のDOMには段落末マーカー内の入力などが残る。再描画前の位置で確定後のカーソルを上書きしない。
    if (this.busy) return;
    const selection = this.#readSelection();
    if (!selection) return;
    const changed = this.selection.anchor !== selection.anchor || this.selection.focus !== selection.focus;
    this.selection = selection;
    if (changed) {
      this.#typingStyle = {};
      this.#typingAt = null;
      this.#options.onSelectionChange?.();
    }
    // クリックや矢印キーでブラウザが句読点のぶら下げの中などにカーソルを置いたら、同じテキストの位置の正しい DOM の位置に移す。
    // 移した後の selectionchange では、もう移さないので繰り返さない。
    const sel = this.#root!.ownerDocument.getSelection()!;
    if (isAvoidedPosition(sel.anchorNode!) || isAvoidedPosition(sel.focusNode!)) this.#restoreSelection();
  };

  // -------------------------------------------------------------------------

  /** 手入力の半角スペースだけを契機に、段落先頭の記号を段落書式へ変える。 */
  #autoBullet(from: number, to: number): boolean {
    if (from !== to || this.busy) return false;
    const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    const { index, offset } = resolvePosition(body, from);
    const paragraph = body.paragraphs[index]!;
    if (paragraph.bullet.kind !== "none" || offset < 1 || offset > 6) return false;
    const start = from - offset;
    const prefix = extractText(body, start, from)[0]!
      .inlines.map((i) => (i.type === "text" ? i.text : "\n"))
      .join("");
    let bullet: Paragraph["bullet"];
    if (prefix === "*" || prefix === "-") bullet = { kind: "char", char: "•", size: 100000, font: { kind: "name", value: "Arial" } };
    else if (/^[1-9]\d{0,4}\.$/.test(prefix) && Number(prefix.slice(0, -1)) <= 32767)
      bullet = { kind: "number", scheme: "arabicPeriod", startAt: Number(prefix.slice(0, -1)), restart: true };
    else return false;
    const operations = replaceTextRange(
      this.#editor.deck,
      { elementId: this.elementId, cellId: this.cellId, textSlot: this.textSlot },
      start,
      from,
      "",
    );
    operations.push(
      ...setParagraphStyle(
        this.#editor.deck,
        {
          elementId: this.elementId,
          ...(this.cellId ? { cellId: this.cellId } : {}),
          ...(this.textSlot ? { textSlot: this.textSlot } : {}),
          from,
          to: from,
        },
        { bullet },
      ),
    );
    this.#typingStyle = this.currentStyle;
    this.#typingAt = start;
    // 記号の削除と書式変更は1回で取り消せるようにし、前後の文字入力とはまとめない。
    this.#apply(operations, start);
    return true;
  }

  #exitBullet(pos: number, emptyOnly: boolean): boolean {
    const body = getTextBody(this.#editor.deck, this.elementId, this.cellId, this.textSlot);
    const { index, offset } = resolvePosition(body, pos);
    const paragraph = body.paragraphs[index]!;
    if (offset !== 0 || paragraph.bullet.kind === "none" || (emptyOnly && paragraphLength(paragraph) !== 0)) return false;
    this.#apply(
      setParagraphStyle(
        this.#editor.deck,
        {
          elementId: this.elementId,
          ...(this.cellId ? { cellId: this.cellId } : {}),
          ...(this.textSlot ? { textSlot: this.textSlot } : {}),
          from: pos,
          to: pos,
        },
        { bullet: { kind: "none" } },
      ),
      pos,
    );
    return true;
  }

  #replace(from: number, to: number, text: string, merge?: string, softBreak = false): void {
    text = text.replace(/\r\n?/g, "\n");
    if (this.#typingAt !== from) this.#typingStyle = {};
    const operations = softBreak
      ? insertLineBreak(this.#editor.deck, { elementId: this.elementId, cellId: this.cellId, textSlot: this.textSlot }, from, to)
      : replaceTextRange(this.#editor.deck, { elementId: this.elementId, cellId: this.cellId, textSlot: this.textSlot }, from, to, text);
    if (text && Object.keys(this.#typingStyle).length)
      for (const op of operations)
        if (op.type === "replaceText")
          op.paragraphs = op.paragraphs.map((p) => ({
            ...p,
            endStyle: applyStylePatch(p.endStyle, this.#typingStyle),
            inlines: p.inlines.map((i) => ({ ...i, style: applyStylePatch(i.style, this.#typingStyle) })),
          }));
    this.#typingAt = from + text.length;
    this.#apply(operations, from + text.length, merge);
  }

  /** Commits a change of this editing, whose notification leaves the selection to the editing (see documentChanged). */
  #transact(input: TransactionInput): TransactionResult {
    const version = this.#editor.version;
    this.#ownVersion = version + 1;
    try {
      return this.#editor.transact(input);
    } finally {
      // A change that fails or leaves the document as it was is not notified.
      if (this.#editor.version === version) this.#ownVersion = null;
    }
  }

  /** 操作を確定し、カーソルを caret に置く。選択範囲は描き直し（attach）より前に更新しておく。 */
  #apply(operations: Operation[], caret: number, merge?: string): void {
    if (!operations.length) return;
    const before = this.selection;
    this.selection = { anchor: caret, focus: caret };
    const result = this.#transact({
      operations,
      origin: "user",
      label: this.#options.labels.typing,
      ...(merge ? { mergeKey: mergeKeyOf(merge, this.elementId, this.cellId ?? "", this.textSlot ?? "") } : {}),
    });
    if (!result.ok) this.selection = before;
  }

  /** 入力が置き換える範囲。ブラウザが示す範囲（単語単位の削除など）があればそれを使う。 */
  #targetRange(e: InputEvent): [number, number] {
    const root = this.#root!;
    // IME確定直後のDOMはまだ描き直していないため、続く入力も確定済みの文書位置を使う。
    const target = this.#settling ? undefined : e.getTargetRanges?.()[0];
    if (target && root.contains(target.startContainer)) {
      const a = textPositionFromDom(root, target.startContainer, target.startOffset);
      const b = textPositionFromDom(root, target.endContainer, target.endOffset);
      return [Math.min(a, b), Math.max(a, b)];
    }
    const from = Math.min(this.selection.anchor, this.selection.focus);
    const to = Math.max(this.selection.anchor, this.selection.focus);
    if (from !== to) return [from, to];
    if (e.inputType === "deleteContentBackward") return this.#charRange(from, -1);
    if (e.inputType === "deleteContentForward") return this.#charRange(from, 1);
    return [from, to];
  }

  #readSelection(): TextSelection | null {
    const root = this.#root;
    const sel = root?.ownerDocument.getSelection();
    if (!root || !sel?.anchorNode || !sel.focusNode || !root.contains(sel.anchorNode) || !root.contains(sel.focusNode)) return null;
    return {
      anchor: textPositionFromDom(root, sel.anchorNode, sel.anchorOffset),
      focus: textPositionFromDom(root, sel.focusNode, sel.focusOffset),
    };
  }

  #restoreSelection(): void {
    const root = this.#root!;
    const sel = root.ownerDocument.getSelection();
    if (!sel) return;
    const a = domFromTextPosition(root, this.selection.anchor);
    const f = domFromTextPosition(root, this.selection.focus);
    sel.setBaseAndExtent(a.node, a.offset, f.node, f.offset);
  }
}

/**
 * Maps a range of the text through a change made elsewhere: a caret moves after text inserted at it, and a range does
 * not take in text inserted at its ends.
 */
function mapRange(from: number, to: number, change: { from: number; to: number; length: number }): [number, number] {
  if (from === to) {
    const pos = mapTextPosition(from, change, 1);
    return [pos, pos];
  }
  return [mapTextPosition(from, change, 1), mapTextPosition(to, change, -1)];
}

import {
  type Deck,
  extractText,
  type FindOptions,
  findText,
  getTextBody,
  locateElement,
  replaceMatches,
  type TextMatch,
} from "@ptica/core/app-api";
import { domFromTextPosition, drawnElement } from "@ptica/renderer/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { topLevelId } from "./canvas-state.ts";
import { findTextHost } from "./canvas-text-host.ts";
import { FindPanel } from "./find-panel.ts";

/** Find and replace. */
export type CanvasFindApi = Pick<CanvasFind, "open" | "close" | "search" | "next" | "replaceCurrent" | "replaceAll" | "panel">;

/** What find and replace use of the canvas. */
type FindHost = Pick<
  CanvasHost,
  | "doc"
  | "slideElement"
  | "translate"
  | "el"
  | "editor"
  | "model"
  | "editing"
  | "zoom"
  | "shownDeck"
  | "editable"
  | "batch"
  | "afterCommit"
  | "notify"
  | "commit"
  | "showMessage"
  | "show"
  | "closeDesign"
  | "select"
  | "exitMode"
  | "startEditing"
  | "selectText"
  | "focus"
>;

const SLIDES_ONLY = "検索できるのは、スライドの文字だけです";

type TextMatchIn = Extract<TextMatch, { elementId: string }>;

/** Find and replace: the search, and the mark on the match. */
export class CanvasFind {
  /** The layer of the marks on the match. */
  readonly layer: HTMLElement;
  private readonly _panel: FindPanel;
  private readonly _h: FindHost;

  constructor(host: FindHost) {
    this._h = host;
    this.layer = host.el("div", "pg-find-hits");
    this._panel = new FindPanel(
      host.doc,
      {
        search: (query, options) => this.search(query, options),
        move: (direction) => this.next(direction),
        replace: (text) => this.replaceCurrent(text),
        replaceAll: (text) => this.replaceAll(text),
        close: () => this.close(),
      },
      (text) => host.translate(text),
    );
  }

  /** The search box, hidden while it is closed. The canvas leaves it out of the page when the host has its own. */
  get panel(): HTMLElement {
    return this._panel.element;
  }

  /** Refreshing the panel count does not show a new match or authorize replacing it. */
  private _shownMatch: TextMatch | undefined;

  /** The search, and the shown document that its matches were found in. */
  private _find: { query: string; options: FindOptions; matches: TextMatch[]; index: number; source: Deck | null } = {
    query: "",
    options: {},
    matches: [],
    index: -1,
    source: null,
  };

  /**
   * Opens the search box. Words selected in the text being edited, which goes on, are what it searches for. It looks
   * through the text of slides only, so while a layout or a master shows it offers to go back to the slide first.
   */
  open(replace = false): void {
    if (!this._h.editable()) return;
    if (this._h.model.design) {
      const goBack = () => {
        // The person can take the offer later, when a host has locked the canvas and the search would not open.
        if (!this._h.editable()) return;
        this._h.closeDesign();
        this.open(replace);
      };
      this._h.showMessage(SLIDES_ONLY, { label: this._h.translate("編集に戻って検索"), run: goBack });
      return;
    }
    const editing = this._h.editing;
    const body = editing && getTextBody(this._h.editor.deck, editing.elementId, editing.cellId, editing.textSlot);
    const { from, to } = editing?.range ?? { from: 0, to: 0 };
    const text =
      body && from !== to ? extractText(body, from, to).map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join("")) : [];
    this._panel.open(replace, text.length === 1 ? text[0] : undefined);
    this._h.notify({ kind: "layout" });
  }

  /**
   * Closes the search box, and leaves the person at the match that it shows, whose text is then selected. A person who went
   * on with something else in the meantime stays there.
   */
  close(): void {
    const { matches, index } = this._find;
    const { model } = this._h;
    const shown = matches[index] === this._shownMatch ? this._shownMatch : undefined;
    const stayed = shown?.slideId === model.slideId && !model.elements.ids.length;
    const found = shown && (stayed || this._isEdited(shown)) ? shown : undefined;
    this._leave(found?.notes ? { from: found.from, to: found.to } : null);
    if (found?.notes) return;
    if (found?.dataText !== undefined) this._h.select([this._topLevel(found)]);
    else if (found) {
      const { elementId, cellId, textSlot } = found;
      if (!this._isEdited(found)) this._h.startEditing(elementId, { ...(cellId && { cellId }), ...(textSlot && { textSlot }) });
      if (this._isEdited(found)) {
        this._h.selectText(found.from, found.to);
        return;
      }
    }
    this._h.focus();
  }

  /** Closes the search box from the canvas, where the person already went on. Returns false when it was not open. */
  dismiss(): boolean {
    if (!this._panel.isOpen) return false;
    this._leave(null);
    return true;
  }

  private _leave(notes: { from: number; to: number } | null): void {
    this._panel.close();
    this._shownMatch = undefined;
    this._find = { query: "", options: {}, matches: [], index: -1, source: null };
    this.layer.replaceChildren();
    this._h.notify({ kind: "find-match", notes, closed: true });
    this._h.notify({ kind: "layout" });
  }

  private _topLevel(match: TextMatchIn): string {
    return topLevelId(this._h.model, this._h.shownDeck(), match.elementId);
  }

  private _matches(source: Deck, query: string, options: FindOptions): TextMatch[] {
    return findText(source, query, options, this._h.editor.extensions);
  }

  /** Whether the match is in the text being edited. Moving to one elsewhere leaves that text. */
  private _isEdited(match: TextMatch): boolean {
    const { editing } = this._h;
    return (
      !!editing &&
      !match.notes &&
      match.dataText === undefined &&
      match.elementId === editing.elementId &&
      match.cellId === editing.cellId &&
      match.textSlot === editing.textSlot
    );
  }

  search(query: string, options: FindOptions): void {
    const source = this._h.shownDeck();
    const matches = this._matches(source, query, options);
    // Start at the selection of the text being edited, or else at the first match on the shown slide or after it. While a
    // layout or a master shows, that is the slide from before.
    const caret = this._h.editing?.range.from ?? 0;
    const order = new Map(source.slides.map((s, i) => [s.id, i]));
    const { slideId, design } = this._h.model;
    const start = order.get((design ? design.back.slideId : slideId) ?? "") ?? 0;
    const edited = matches.findIndex((m) => this._isEdited(m) && m.from >= caret);
    const index = edited >= 0 ? edited : matches.findIndex((m) => order.get(m.slideId)! >= start);
    this._find = { query, options, matches, index: matches.length ? Math.max(0, index) : -1, source };
    this._showMatch();
  }

  next(direction: 1 | -1 = 1): void {
    this._findAgain();
    const { matches, index } = this._find;
    // With no current match, start at the first result going forward or the last going back.
    if (matches.length) {
      const start = matches[index] === this._shownMatch ? index : direction === 1 ? -1 : 0;
      this._find.index = (start + direction + matches.length) % matches.length;
    }
    this._showMatch();
  }

  /**
   * Replaces the current match and moves to the next. It replaces only the match that is shown: when the document
   * changed since then, it finds the matches again and shows the current one instead, since the person has not seen it.
   */
  replaceCurrent(text: string): void {
    if (!this._h.editable()) return;
    this._findAgain();
    const match = this._find.matches[this._find.index];
    if (!match || match !== this._shownMatch) {
      this._showMatch();
      return;
    }
    this._replaceMatches([match], text, "置換");
  }

  /** Replaces every match, found again first when the document changed since the search. */
  replaceAll(text: string): void {
    if (!this._h.editable()) return;
    this._findAgain();
    const { matches } = this._find;
    if (!matches.length) return;
    if (this._replaceMatches(matches, text, "すべて置換")) this._h.showMessage(`${matches.length}件を置換しました`);
  }

  private _replaceMatches(matches: readonly TextMatch[], text: string, label: string): boolean {
    return this._h.batch(() => {
      const { deck, extensions } = this._h.editor;
      const done = this._h.commit(replaceMatches(deck, matches, text, extensions), label);
      const { query, options } = this._find;
      const source = this._h.shownDeck();
      const remaining = this._matches(source, query, options);
      const index = remaining.length ? this._find.index % remaining.length : -1;
      this._find = { ...this._find, matches: remaining, index, source };
      this._showMatch();
      return done;
    });
  }

  /** Keeps no match whose place moved when the shown document changed after the search. */
  refresh(): void {
    if (!this._panel.isOpen || !this._findAgain()) return;
    this._panel.show(-1, this._find.matches.length, this._find.query);
    this.layer.replaceChildren();
    if (this._shownMatch?.notes) this._h.notify({ kind: "find-match", notes: null });
  }

  /**
   * Finds the matches again when the shown document is not the one they were found in, as after an edit in the same
   * batch or in another document at the same version. Returns whether it did.
   */
  private _findAgain(): boolean {
    const source = this._h.shownDeck();
    if (!this._find.query || this._find.source === source) return false;
    const { query, options } = this._find;
    const matches = this._matches(source, query, options);
    const index = Math.min(Math.max(0, this._find.index), matches.length - 1);
    this._find = { ...this._find, matches, index, source };
    return true;
  }

  /**
   * Shows the current match: its slide, then a mark over the text once that slide is drawn. Nothing is selected, since the
   * next key would change it and its controls would cover the slide.
   */
  private _showMatch(): void {
    const { matches, index, query } = this._find;
    this._panel.show(index, matches.length, query);
    this.layer.replaceChildren();
    const match = matches[index];
    this._shownMatch = match;
    if (!match) {
      this._h.notify({ kind: "find-match", notes: null });
      return;
    }
    this._h.batch(() => {
      if (match.slideId !== this._h.model.slideId) this._h.show(match.slideId);
      if (match.notes) {
        this._h.select([]);
        this._h.notify({ kind: "find-match", notes: { from: match.from, to: match.to } });
        return;
      }
      if (!this._isEdited(match)) {
        this._h.exitMode("text");
        this._h.select([]);
      }
      this._h.afterCommit(() => {
        // Another match may have been shown in the meantime.
        if (this._find.matches[this._find.index] === match) this._drawMatch(match);
      });
      this._h.notify({ kind: "find-match", notes: null });
    });
  }

  /** Puts marks over the match, and leaves the focus in the search box. */
  private _drawMatch(match: TextMatchIn): void {
    const origin = this._h.slideElement.getBoundingClientRect();
    let first: HTMLElement | undefined;
    for (const rect of match.dataText === undefined ? this._bodyRects(match) : this._dataRects(match.elementId, match.dataText, match)) {
      const node = this._h.el("div", "pg-find-hit");
      Object.assign(node.style, {
        left: `${(rect.left - origin.left) / this._h.zoom}px`,
        top: `${(rect.top - origin.top) / this._h.zoom}px`,
        width: `${rect.width / this._h.zoom}px`,
        height: `${rect.height / this._h.zoom}px`,
      });
      first ??= node;
      this.layer.append(node);
    }
    first?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  }

  private _bodyRects(match: TextMatchIn): Iterable<DOMRect> {
    const root = findTextHost(this._h.slideElement, match, undefined);
    if (!root) return [];
    const start = domFromTextPosition(root, match.from),
      end = domFromTextPosition(root, match.to);
    return this._rects(start.node, start.offset, end.node, end.offset);
  }

  /**
   * The place of a text of the data where the renderer of the element drew it whole. The extension names the texts in the
   * order in which it draws them, which tells equal ones apart. Of a text that is not drawn like that, as a category
   * without a label, the whole element is the place.
   */
  private _dataRects(id: string, index: number, { from, to }: TextMatch): Iterable<DOMRect> {
    const drawn = drawnElement(this._h.slideElement, id);
    const element = locateElement(this._h.shownDeck(), id)?.element;
    if (!drawn || element?.type !== "custom") return [];
    const texts: string[] = [];
    this._h.editor.extensions.mapText(element, (text) => {
      texts.push(text);
      return text;
    });
    const text = texts[index]!;
    const nodes: Text[] = [];
    const walker = this._h.doc.createTreeWalker(drawn, 4 /* NodeFilter.SHOW_TEXT */);
    while (walker.nextNode()) if ((walker.currentNode as Text).data === text) nodes.push(walker.currentNode as Text);
    const same = texts.flatMap((other, i) => (other === text ? [i] : []));
    const node = nodes.length === same.length ? nodes[same.indexOf(index)] : undefined;
    return node ? this._rects(node, from, node, to) : [drawn.getBoundingClientRect()];
  }

  private _rects(startNode: Node, start: number, endNode: Node, end: number): Iterable<DOMRect> {
    const range = this._h.doc.createRange();
    range.setStart(startNode, start);
    range.setEnd(endNode, end);
    return range.getClientRects();
  }
}

import { type Deck, extractText, type FindOptions, findText, getTextBody, replaceMatches, type TextMatch } from "@ptica/core/app-api";
import { domFromTextPosition } from "@ptica/renderer/adapter";
import type { CanvasInternals } from "./canvas-internals.ts";
import { FindPanel } from "./find-panel.ts";
import type { SlideCanvas } from "./slide-canvas.ts";

/** 検索と置換の操作。 */
export type CanvasFindApi = Pick<CanvasFind, "open" | "close" | "search" | "next" | "replaceCurrent" | "replaceAll">;

/** 検索と置換。検索の状態と一致の表示を持つ。 */
export class CanvasFind {
  /** 一致の位置を示す層。 */
  readonly layer: HTMLElement;
  private readonly _panel: FindPanel;
  private readonly _h: CanvasInternals;
  private readonly _c: SlideCanvas;

  constructor(internals: CanvasInternals) {
    this._h = internals;
    this._c = internals.canvas;
    this.layer = internals.el("div", "pg-find-hits");
    this._panel = new FindPanel(
      internals.doc,
      {
        search: (query, options) => this.search(query, options),
        move: (direction) => this.next(direction),
        replace: (text) => this.replaceCurrent(text),
        replaceAll: (text) => this.replaceAll(text),
        close: () => this.close(),
      },
      internals.translate,
    );
  }

  /** パネルの要素。標準の検索パネルを使わないときは配置しない。 */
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

  // -------------------------------------------------------------------------
  // 検索と置換

  /** 検索の窓を開く。文字の編集中は選択中の文字を検索語にする。 */
  open(replace = false): void {
    const editing = this._h.editing();
    if (this._c.previewId !== null || editing?.busy) return;
    const selection = editing?.selection;
    const body = editing && getTextBody(this._c.editor.deck, editing.elementId, editing.cellId, editing.textSlot);
    const from = selection ? Math.min(selection.anchor, selection.focus) : 0,
      to = selection ? Math.max(selection.anchor, selection.focus) : 0;
    const text =
      body && from !== to ? extractText(body, from, to).map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join("")) : [];
    this._c.exitMode("text");
    this._panel.open(replace, text.length === 1 ? text[0] : undefined);
  }

  close(): void {
    this._panel.close();
    this._shownMatch = undefined;
    this._find = { query: "", options: {}, matches: [], index: -1, source: null };
    this.layer.replaceChildren();
    this._h.element.focus({ preventScroll: true });
  }

  search(query: string, options: FindOptions): void {
    const source = this._c.shownDeck();
    const matches = findText(source, query, options);
    // Start at the first match on the shown slide or after it.
    const current = source.slides[this._c.state.slideIndex]?.id;
    const order = new Map(source.slides.map((s, i) => [s.id, i]));
    const start = order.get(current ?? "") ?? 0;
    const index = matches.findIndex((m) => order.get(m.slideId)! >= start);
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
    if (this._c.previewId !== null) return;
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
    if (this._c.previewId !== null) return;
    this._findAgain();
    const { matches } = this._find;
    if (!matches.length) return;
    if (this._replaceMatches(matches, text, "すべて置換")) this._c.setStatus(`${matches.length}件を置換しました`);
  }

  private _replaceMatches(matches: readonly TextMatch[], text: string, label: string): boolean {
    return this._h.batch(() => {
      this._c.exitMode("text");
      const done = this._h.commit(replaceMatches(this._c.editor.deck, matches, text), label);
      const { query, options } = this._find;
      const source = this._c.shownDeck();
      const remaining = findText(source, query, options);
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
  }

  /**
   * Finds the matches again when the shown document is not the one they were found in, as after an edit in the same
   * batch or in another document at the same version. Returns whether it did.
   */
  private _findAgain(): boolean {
    const source = this._c.shownDeck();
    if (!this._find.query || this._find.source === source) return false;
    const { query, options } = this._find;
    const matches = findText(source, query, options);
    const index = Math.min(Math.max(0, this._find.index), matches.length - 1);
    this._find = { ...this._find, matches, index, source };
    return true;
  }

  /** Shows the current match: its slide and element, then a mark over the text once that slide is drawn. */
  private _showMatch(): void {
    const { matches, index, query } = this._find;
    this._panel.show(index, matches.length, query);
    this.layer.replaceChildren();
    const match = matches[index];
    this._shownMatch = match;
    if (!match) return;
    this._h.batch(() => {
      const slide = this._c.shownDeck().slides.findIndex((s) => s.id === match.slideId);
      if (slide !== this._c.state.slideIndex) this._c.selectSlide(slide);
      if (match.notes) {
        this._c.select([]);
        this._h.notify({ kind: "find-match", notes: true });
        this._c.setStatus(`スライド${slide + 1}の発表者ノートに一致: ${match.text}`);
        return;
      }
      this._c.select([this._h.topLevelId(match.elementId)]);
      this._h.afterCommit(() => {
        // Another match may have been shown in the meantime.
        if (this._find.matches[this._find.index] === match) this._drawMatch(match);
      });
      this._h.notify({ kind: "find-match", notes: false });
    });
  }

  /** 検索の窓に入力を続けられるよう、文字の編集を始めず、一致の範囲に印を重ねる。 */
  private _drawMatch(match: Extract<TextMatch, { elementId: string }>): void {
    const element = this._h.element.querySelector<HTMLElement>(`[data-element-id="${CSS.escape(match.elementId)}"]`);
    const owner = match.cellId ? element?.querySelector<HTMLElement>(`[data-cell-id="${CSS.escape(match.cellId)}"]`) : element;
    const root = match.textSlot
      ? element?.querySelector<HTMLElement>(`:scope > [data-text-slot="${CSS.escape(match.textSlot)}"]`)
      : owner?.querySelector<HTMLElement>(":scope > .cx-text");
    if (!root) return;
    const start = domFromTextPosition(root, match.from),
      end = domFromTextPosition(root, match.to);
    const range = this._h.doc.createRange();
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    const origin = this._h.element.getBoundingClientRect();
    let first: HTMLElement | undefined;
    for (const rect of range.getClientRects()) {
      const node = this._h.el("div", "pg-find-hit");
      Object.assign(node.style, {
        left: `${(rect.left - origin.left) / this._c.state.view.zoom}px`,
        top: `${(rect.top - origin.top) / this._c.state.view.zoom}px`,
        width: `${rect.width / this._c.state.view.zoom}px`,
        height: `${rect.height / this._c.state.view.zoom}px`,
      });
      first ??= node;
      this.layer.append(node);
    }
    first?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  }
}

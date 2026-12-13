import { extractText, type FindOptions, findText, getTextBody, replaceMatches, type TextMatch } from "@ptica/core/app-api";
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

  private _find: { query: string; options: FindOptions; matches: TextMatch[]; index: number; version: number } = {
    query: "",
    options: {},
    matches: [],
    index: -1,
    version: -1,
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
    this._find = { query: "", options: {}, matches: [], index: -1, version: -1 };
    this.layer.replaceChildren();
    this._h.element.focus({ preventScroll: true });
  }

  search(query: string, options: FindOptions): void {
    const matches = findText(this._c.shownDeck(), query, options);
    // 開いているスライド以降の最初の一致から始める。
    const current = this._c.shownDeck().slides[this._c.state.slideIndex]?.id;
    const order = new Map(this._c.shownDeck().slides.map((s, i) => [s.id, i]));
    const start = order.get(current ?? "") ?? 0;
    const index = matches.findIndex((m) => order.get(m.slideId)! >= start);
    this._find = { query, options, matches, index: matches.length ? Math.max(0, index) : -1, version: this._c.editor.version };
    this._showMatch();
  }

  next(direction: 1 | -1 = 1): void {
    const { matches, index } = this._find;
    if (!matches.length) return;
    this._find.index = (index + direction + matches.length) % matches.length;
    this._showMatch();
  }

  /** 現在の一致を置き換えて次へ進む。 */
  replaceCurrent(text: string): void {
    const match = this._find.matches[this._find.index];
    if (!match || this._c.previewId !== null) return;
    const { index } = this._find;
    this._replaceMatches([match], text, "置換");
    const matches = this._find.matches;
    this._find.index = matches.length ? index % matches.length : -1;
    this._showMatch();
  }

  replaceAll(text: string): void {
    const { matches } = this._find;
    if (!matches.length || this._c.previewId !== null) return;
    if (this._replaceMatches(matches, text, "すべて置換")) this._c.setStatus(`${matches.length}件を置換しました`);
  }

  private _replaceMatches(matches: readonly TextMatch[], text: string, label: string): boolean {
    return this._h.batch(() => {
      this._c.exitMode("text");
      const done = this._h.commit(replaceMatches(this._c.editor.deck, matches, text), label);
      const { query, options } = this._find;
      this._find = { ...this._find, matches: findText(this._c.editor.deck, query, options), version: this._c.editor.version };
      this._showMatch();
      return done;
    });
  }

  /** 検索の後に文書が変わったら、位置がずれた一致を残さない。 */
  refresh(): void {
    if (!this._panel.isOpen || this._find.version === this._c.editor.version || !this._find.query) return;
    const { query, options } = this._find;
    const matches = findText(this._c.editor.deck, query, options);
    this._find = { ...this._find, matches, index: Math.min(this._find.index, matches.length - 1), version: this._c.editor.version };
    this._panel.show(this._find.index, matches.length, query);
    this.layer.replaceChildren();
  }

  /** Shows the current match: its slide and element, then a mark over the text once that slide is drawn. */
  private _showMatch(): void {
    const { matches, index, query } = this._find;
    this._panel.show(index, matches.length, query);
    this.layer.replaceChildren();
    const match = matches[index];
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

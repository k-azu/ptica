import { alignBulletAdvances } from "./bullet-advances.ts";
import {
  alignmentRaise,
  type BaselineInput,
  baselineOffset,
  characterWidth,
  type FontMetricsProvider,
  fontLineGap,
  type Glyph,
} from "./metrics.ts";
import { updateStackedText } from "./stacked-text.ts";
import { LINE_HEIGHT_FACTOR } from "./style.ts";
import { alignTabs } from "./tabs.ts";
import { textAxes } from "./text-axes.ts";

interface Character {
  node: Text;
  from: number;
  to: number;
  /** 下から上へ書く句読点は、負の字間で字形の位置も動く分を戻す。 */
  offset?: number;
}

interface Line {
  top: number;
  height: number;
  left: number;
  right: number;
  excluded: number;
  characters: Character[];
}

export interface RefreshOptions {
  /** 寸法の取得方法を更新する。省略すると描画時または前回の再計測の指定を使う。 */
  fontMetrics?: FontMetricsProvider;
}

/** Text that is aligned to the largest text of its line, as `data-line-align` has it. */
export interface LineAlign {
  glyph: Glyph;
  largest: Glyph;
}

// 編集側が再計測するときも、描画時の取得方法を引き継ぐ。段落が破棄されたら保持しない。
const paragraphMetrics = new WeakMap<HTMLElement, FontMetricsProvider>();

export function updateBaseline(p: HTMLElement, input: BaselineInput, provider?: FontMetricsProvider): void {
  if (provider) paragraphMetrics.set(p, provider);
  // 固定行間には余白を足さない。割合行間ではブラウザの行ボックスが余白を上下へ分配する。
  // 元のinputを保持するので、フォント読み込み後の再計測で二重に足されない。
  if (input.diagram && !input.lineHeight.endsWith("px")) {
    const gap = fontLineGap(p.ownerDocument, input.glyphFamily, paragraphMetrics.get(p));
    p.style.lineHeight = String(Number(input.lineHeight) * (1 + gap / LINE_HEIGHT_FACTOR));
  }
  let offset = baselineOffset(p.ownerDocument, input, paragraphMetrics.get(p));
  const step = Number(p.dataset.advanceStep);
  if (p.querySelector(".cx-bullet") && step > 0) offset = Math.round(offset / step) * step;
  p.style.setProperty("--cx-baseline-offset", `${offset}px`);
  if (!input.fontAlign) return;
  for (const span of p.querySelectorAll<HTMLElement>("[data-line-align]")) {
    const { glyph, largest } = JSON.parse(span.dataset.lineAlign!) as LineAlign;
    span.style.verticalAlign = `${alignmentRaise(p.ownerDocument, input.fontAlign, glyph, largest, paragraphMetrics.get(p))}px`;
  }
}

/**
 * フォントの読み込みやテキストのDOM変更後に横揃え・基準線を再計測する。
 * DOMの文字ノードを分割するため、IME変換中や選択範囲を保存していない編集中には呼ばない。
 */
export function refreshTextLayout(root: HTMLElement, options: RefreshOptions = {}): void {
  const paragraphs = root.matches(".cx-p") ? [root] : [...root.querySelectorAll<HTMLElement>(".cx-p")];
  for (const p of paragraphs) {
    if (p.querySelector("[data-stacked-run]")) updateStackedText(p, options.fontMetrics);
    if (p.dataset.baseline) {
      const input = JSON.parse(p.dataset.baseline) as BaselineInput;
      updateBaseline(p, input, options.fontMetrics);
    }
  }
  // 幅は描画のときに文書から決めた値。ここでレイアウトを読むと、編集の入力ごとに計算が走る。
  alignParagraphs(paragraphs.map((p) => ({ paragraph: p, width: Number(p.dataset.layoutWidth) })));
}

export interface ParagraphAlignment {
  paragraph: HTMLElement;
  /** 図形の左右の余白を除いた幅（px）。 */
  width: number;
}

interface Measured {
  p: HTMLElement;
  clone: HTMLElement;
  style: CSSStyleDeclaration;
  axes: ReturnType<typeof textAxes>;
  factor: number;
  marks: { mark: HTMLElement; original: HTMLElement; width: number; spacing: number }[];
}

/**
 * 複数の段落の句読点の幅と横揃えをまとめて測る。段落ごとに計測用の複製を文書へ入れて読むと、
 * 段落の数だけレイアウトの計算が走る。全段落の複製を1つの計測領域に置き、読み取りと書き込みを
 * 段階ごとにまとめて、レイアウトの計算を段落の数によらない回数にする。各段落の結果は1段落ずつ測る場合と同じ。
 */
export function alignParagraphs(items: readonly ParagraphAlignment[]): void {
  const pending = new Map<Document, { p: HTMLElement; width: number }[]>();
  for (const { paragraph: p, width } of items) {
    alignBulletAdvances(p);
    const axes = textAxes(p);
    alignTabs(p, width);
    for (const span of p.querySelectorAll("[data-align-fragment]")) span.replaceWith(...span.childNodes);
    p.normalize();
    // 句読点の実幅と横揃えだけを測る。句読点のない段落ではレイアウトを測らない（基準線は metrics.ts で計算する）。
    if (!p.querySelector("[data-hang-mark]")) continue;
    // 左揃えでは行の位置を測る必要がない。句読点の実幅を Canvas で求め、レイアウトを測らない。
    if (!axes.vertical && !["center", "right", "justify"].includes(p.style.textAlign) && setMarkWidthsFromCanvas(p)) continue;
    const doc = p.ownerDocument;
    if (!doc.body || !doc.defaultView || !Number.isFinite(width) || width <= 0) continue;
    const list = pending.get(doc) ?? [];
    list.push({ p, width });
    pending.set(doc, list);
  }
  for (const [doc, list] of pending) measureParagraphs(doc, list);
}

function measureParagraphs(doc: Document, list: { p: HTMLElement; width: number }[]): void {
  const view = doc.defaultView!;
  const container = doc.createElement("div");
  Object.assign(container.style, { position: "fixed", visibility: "hidden", pointerEvents: "none", left: "0", top: "0" });
  const entries = list.map(({ p, width }) => {
    const frame = doc.createElement("div");
    const axes = textAxes(p);
    frame.style[axes.dimension] = `${width}px`;
    const clone = p.cloneNode(true) as HTMLElement;
    clone.removeAttribute("contenteditable");
    clone.style.setProperty("--cx-baseline-offset", "0px");
    frame.append(clone);
    container.append(frame);
    return { p, clone, axes };
  });
  // 元のDOMを一時移動すると、フォーカスや選択範囲が失われるため、クローンで測る。
  doc.body.append(container);
  try {
    const range = doc.createRange();
    // 読み取り: 描画されない段落は測らない。
    const measured: Measured[] = entries
      .filter(({ clone, axes }) => axes.rect(clone.getBoundingClientRect()).height)
      .map(({ p, clone, axes }) => ({
        p,
        clone,
        style: view.getComputedStyle(clone),
        axes,
        factor: p.style.textAlign === "center" ? 0.5 : p.style.textAlign === "right" ? 1 : 0,
        marks: [],
      }));
    // 書き込み: 両端揃えによって配られた字間を、フォント本来の句読点幅に含めない。
    for (const item of measured) {
      if (item.p.style.textAlign === "justify") item.clone.style.textAlign = "left";
      const originalMarks = [...item.p.querySelectorAll<HTMLElement>("[data-hang-mark]")];
      item.marks = [...item.clone.querySelectorAll<HTMLElement>("[data-hang-mark]")]
        .map((mark, index) => ({ mark, original: originalMarks[index]! }))
        // 編集中に本来の幅へ戻した句読点には、二重の補正をかけない。
        .filter(({ mark }) => mark.style.letterSpacing.startsWith("calc("))
        .map((entry) => ({ ...entry, width: 0, spacing: 0 }));
      for (const { mark } of item.marks) mark.style.letterSpacing = "";
    }
    // 読み取り: 句読点の実幅。
    for (const item of measured)
      for (const mark of item.marks) {
        range.selectNodeContents(mark.mark);
        mark.width = item.axes.rect(range.getBoundingClientRect()).width;
        mark.spacing = parseFloat(view.getComputedStyle(mark.mark).letterSpacing) || 0;
      }
    // 書き込み: Meiryo UIなどの句読点は1emより狭い。字間を含む実幅だけを除き、途中の空白で同じ幅を戻す。
    for (const item of measured) for (const { mark, original, width, spacing } of item.marks) setHang([mark, original], spacing, width);
    // 両端揃えで行内に収まる句読点まで前進幅0にすると、字間を広げすぎる。
    const justified = measured.filter((item) => item.p.style.textAlign === "justify");
    const fitting = justified.map((item) => {
      const right = item.axes.rect(item.clone.getBoundingClientRect()).right;
      return item.marks.filter(({ mark, width }) => {
        range.selectNodeContents(mark);
        return item.axes.rect(range.getBoundingClientRect()).left + width <= right;
      });
    });
    for (const [index, item] of justified.entries()) {
      for (const { mark, original, spacing } of fitting[index]!)
        for (const target of [mark, original]) {
          target.style.letterSpacing = `calc(${spacing}px - 0px)`;
          const spacer = target.nextElementSibling as HTMLElement | null;
          if (spacer?.hasAttribute("data-hang")) spacer.style.display = "none";
        }
      item.clone.style.textAlign = "justify";
    }
    // 読み取り: 中央・右揃えの行の位置。書き込みは全段落を読んだ後に行う。
    const shifts = measured
      .filter((item) => (["center", "right"].includes(item.p.style.textAlign) || item.axes.reversed) && item.marks.length)
      .map((item) => ({ item, pieces: alignmentShifts(item, range) }));
    for (const { item, pieces } of shifts) if (pieces) applyShifts(doc, pieces, item.axes.vertical);
  } finally {
    container.remove();
  }
}

/** 右から左へ書く文字は位置が文字の順に並ばない。空白の詰まる要素では描かれない文字がある。どちらも1文字ずつ測る。 */
const RIGHT_TO_LEFT = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff]/u;
function groupable(node: Text, data: string): boolean {
  if (RIGHT_TO_LEFT.test(data) || !/\S/u.test(data)) return false;
  for (let el = node.parentElement; el && !el.classList.contains("cx-p"); el = el.parentElement)
    if (el.style.whiteSpace && el.style.whiteSpace !== "pre" && el.style.whiteSpace !== "pre-wrap") return false;
  return true;
}

function setHang(targets: HTMLElement[], spacing: number, width: number): void {
  for (const target of targets) {
    target.style.letterSpacing = `calc(${spacing}px - ${width}px)`;
    const spacer = target.nextElementSibling as HTMLElement | null;
    if (spacer?.hasAttribute("data-hang")) {
      spacer.style.display = "";
      spacer.style.letterSpacing = `${width}px`;
    }
  }
}

type Shifts = Map<Text, { from: number; to: number; shift: number }[]>;

/** 中央・右揃えで、ぶら下げた句読点の分だけ各行をずらす量を測る。DOMは変更しない。 */
function alignmentShifts({ p, clone, style, axes, factor, marks }: Measured, range: Range): Shifts | undefined {
  const logicalRect = axes.rect;
  const markWidths = new Map(marks.map((item) => [item.mark, item.width]));
  const originals = textNodes(p);
  const copies = textNodes(clone);
  const available = parseFloat(style[axes.dimension]);
  const lines: Line[] = [];
  const box = (node: Text, from: number, to: number) => {
    range.setStart(node, from);
    range.setEnd(node, to);
    return logicalRect(range.getBoundingClientRect());
  };
  /**
   * 行ごとの区間に分けて行へ加える。区間の中の文字がすべて同じ高さで同じ行に並ぶと確かめられたときだけ使い、
   * 確かめられなければ何も加えずに false を返す（呼び出し側が1文字ずつ測る）。
   */
  const splitByLine = (node: Text, data: string, original: Text): boolean => {
    const starts: number[] = [];
    for (let at = 0; at < data.length; at += data.codePointAt(at)! > 0xffff ? 2 : 1) starts.push(at);
    const end = (i: number) => starts[i + 1] ?? data.length;
    const segments: { rect: ReturnType<typeof box>; from: number; to: number }[] = [];
    for (let i = 0; i < starts.length; ) {
      const first = box(node, starts[i]!, end(i));
      if (!(first.height > 0)) return false;
      let low = i,
        high = starts.length;
      while (high - low > 1) {
        const middle = (low + high) >> 1;
        const rect = box(node, starts[middle]!, end(middle));
        if (rect.height > 0 && Math.abs(rect.top - first.top) < first.height * 0.5) low = middle;
        else high = middle;
      }
      const union = box(node, starts[i]!, end(low));
      const last = box(node, starts[low]!, end(low));
      if (union.top !== first.top || union.height !== first.height || last.top !== first.top) return false;
      segments.push({ rect: union, from: starts[i]!, to: end(low) });
      i = low + 1;
    }
    for (const { rect, from, to } of segments) {
      let line = lines.at(-1);
      if (!line || rect.top >= line.top + line.height * 0.5) {
        line = { top: rect.top, height: rect.height, left: rect.left, right: rect.left, excluded: 0, characters: [] };
        lines.push(line);
      }
      line.height = Math.max(line.height, rect.height);
      line.left = Math.min(line.left, rect.left);
      line.right = Math.max(line.right, rect.right);
      line.excluded = 0;
      line.characters.push({ node: original, from, to });
    }
    return true;
  };
  for (const [index, node] of copies.entries()) {
    if (node.parentElement?.closest(".cx-bullet, [data-hang], [data-end]")) continue;
    const mark = node.parentElement?.closest<HTMLElement>("[data-hang-mark]");
    const fullMarkWidth = mark ? markWidths.get(mark) : undefined;
    // Text.data は読むたびに文字列を作る。文字ごとに読むと文字数の2乗の手間になるので1回だけ読む。
    const data = node.data;
    // 文字の箱の取得は1回ごとに重い。1行に収まる文字の並びは、並び全体の箱を1回で読み、1文字ずつ読まない。
    // 同じ並びの文字は同じ書式なので、1文字ずつ読んだ場合と同じ行・同じ左右端になる。
    if (!mark && data.length && groupable(node, data)) {
      range.setStart(node, 0);
      range.setEnd(node, data.length);
      const rects = [...range.getClientRects()].map(logicalRect);
      if (rects.length === 1 && rects[0]!.height > 0) {
        const rect = rects[0]!;
        let line = lines.at(-1);
        if (!line || rect.top >= line.top + line.height * 0.5) {
          line = { top: rect.top, height: rect.height, left: rect.left, right: rect.left, excluded: 0, characters: [] };
          lines.push(line);
        }
        line.height = Math.max(line.height, rect.height);
        line.left = Math.min(line.left, rect.left);
        line.right = Math.max(line.right, rect.right);
        line.excluded = 0;
        line.characters.push({ node: originals[index]!, from: 0, to: data.length });
        continue;
      }
      // 複数行にまたがる並びは、行の境目だけを二分探索で探し、行ごとにまとめて読む。
      if (rects.length > 1 && splitByLine(node, data, originals[index]!)) continue;
    }
    for (let from = 0; from < data.length; ) {
      const to = from + (data.codePointAt(from)! > 0xffff ? 2 : 1);
      range.setStart(node, from);
      range.setEnd(node, to);
      const rect = logicalRect(range.getBoundingClientRect());
      const excluded = fullMarkWidth === undefined ? 0 : Math.max(0, fullMarkWidth - rect.width);
      if (rect.height > 0) {
        let line = lines.at(-1);
        if (!line || rect.top >= line.top + line.height * 0.5) {
          line = { top: rect.top, height: rect.height, left: rect.left, right: rect.left, excluded: 0, characters: [] };
          lines.push(line);
        }
        line.height = Math.max(line.height, rect.height);
        line.left = Math.min(line.left, rect.left);
        line.right = Math.max(line.right, rect.right + excluded);
        line.excluded = excluded;
        line.characters.push({ node: originals[index]!, from, to, ...(axes.reversed ? { offset: excluded } : {}) });
      }
      from = to;
    }
  }
  if (!lines.length) return undefined;
  // 参照PDFでは、ぶら下がる行がある段落はその最大のはみ出し分も含めて中央に置かれる。
  // 行に収まる句読点は全幅を揃えに含め、収まらない分だけを折り返し幅から除く。
  const overflow = (line: Line, index: number) =>
    style.whiteSpace === "pre"
      ? 0
      : Math.min(line.excluded, Math.max(0, line.right - line.left - available + (index === 0 ? parseFloat(style.textIndent) : 0)));
  const overflows = lines.map(overflow);
  const protrusion = Math.max(...overflows);
  const pieces: Shifts = new Map();
  for (const [index, line] of lines.entries()) {
    const fullWidth = line.right - line.left;
    // pre の長い行はブラウザが先頭に揃えるため、収まらない部分まで左に引かない。
    const shift =
      style.whiteSpace === "pre"
        ? (Math.max(0, available - fullWidth) - Math.max(0, available - fullWidth + line.excluded)) * factor
        : -(line.excluded - overflows[index]!) * factor - (factor === 0.5 ? protrusion / 2 : 0);
    for (const ch of line.characters) {
      const characterShift = shift + (ch.offset ?? 0);
      const list = pieces.get(ch.node) ?? [];
      const last = list.at(-1);
      if (last && last.to === ch.from && last.shift === characterShift) last.to = ch.to;
      else list.push({ from: ch.from, to: ch.to, shift: characterShift });
      pieces.set(ch.node, list);
    }
  }
  return pieces;
}

function applyShifts(doc: Document, pieces: Shifts, vertical: boolean): void {
  for (const [node, fragments] of pieces) {
    const data = node.data;
    const replacement = doc.createDocumentFragment();
    let end = 0;
    for (const part of fragments) {
      // 幅・高さを持たない制御文字なども、文書位置との対応のために残す。
      if (end < part.from) replacement.append(data.slice(end, part.from));
      const text = data.slice(part.from, part.to);
      if (Math.abs(part.shift) < 0.001) replacement.append(text);
      else {
        const span = doc.createElement("span");
        span.dataset.alignFragment = "";
        Object.assign(span.style, { position: "relative", [vertical ? "insetInlineStart" : "left"]: `${part.shift}px` });
        span.textContent = text;
        replacement.append(span);
      }
      end = part.to;
    }
    if (end < data.length) replacement.append(data.slice(end));
    node.replaceWith(replacement);
  }
}

/**
 * Narrows the advance of a hanging punctuation mark by the font's own glyph width, letter spacing included, and gives the
 * same width back through the space after it. It takes from Canvas glyph widths the value that alignParagraphs measures
 * through layout, and returns false without a Canvas.
 */
function setMarkWidthsFromCanvas(p: HTMLElement): boolean {
  const doc = p.ownerDocument;
  const marks = [...p.querySelectorAll<HTMLElement>("[data-hang-mark]")].filter((mark) => mark.style.letterSpacing.startsWith("calc("));
  const widths: { mark: HTMLElement; width: number; spacing: number }[] = [];
  for (const mark of marks) {
    const run = mark.closest<HTMLElement>(".cx-run");
    const family = mark.parentElement?.style.fontFamily;
    if (!run || !family) return false;
    const glyph = characterWidth(
      doc,
      `${run.style.fontStyle} ${run.style.fontWeight} ${run.style.fontSize} ${family}`,
      mark.textContent ?? "",
    );
    if (glyph === undefined) return false;
    const spacing = parseFloat(run.style.letterSpacing) || 0;
    widths.push({ mark, width: glyph + spacing, spacing });
  }
  for (const { mark, width, spacing } of widths) setHang([mark], spacing, width);
  return true;
}

function textNodes(root: HTMLElement): Text[] {
  const walker = root.ownerDocument.createTreeWalker(root, 4 /* SHOW_TEXT */);
  const result: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) result.push(node as Text);
  return result;
}

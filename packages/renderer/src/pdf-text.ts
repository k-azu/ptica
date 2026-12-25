// 描画済みのスライドから、PDFへ重ねる文字とリンクの位置を読み取る。
import { sameLink, type TextLink } from "@ptica/core/engine";
import type { PdfLink, PdfTextRun } from "./pdf-writer.ts";

type Point = { x: number; y: number };

/** 回転・反転を外した配置で測り、変形の行列で実際の位置へ戻す。外接矩形では回転した文字の向きが失われる。 */
function withoutTransforms<T>(root: HTMLElement, run: (matrixOf: (node: Element) => DOMMatrix) => T): T {
  const view = root.ownerDocument.defaultView!;
  const nodes = [...root.querySelectorAll<HTMLElement>("*")].filter(
    (el) => el instanceof view.HTMLElement && el.style.transform && el.style.transform !== "none",
  );
  const transforms = nodes.map((el) => el.style.transform);
  // 変形はCSS変数を含むことがあるので、解決済みの行列で読む。
  const resolved = nodes.map((el) => view.getComputedStyle(el).transform);
  for (const el of nodes) el.style.transform = "none";
  try {
    const own = new Map<Element, DOMMatrix>();
    for (const [i, el] of nodes.entries()) {
      const rect = el.getBoundingClientRect();
      const cx = rect.left + rect.width / 2,
        cy = rect.top + rect.height / 2;
      own.set(
        el,
        new view.DOMMatrix()
          .translate(cx, cy)
          .multiply(new view.DOMMatrix(resolved[i] === "none" ? undefined : resolved[i]))
          .translate(-cx, -cy),
      );
    }
    return run((node) => {
      let matrix = new view.DOMMatrix();
      for (let el: Element | null = node; el && el !== root.parentElement; el = el.parentElement) {
        const m = own.get(el);
        if (m) matrix = m.multiply(matrix);
      }
      return matrix;
    });
  } finally {
    for (const [i, el] of nodes.entries()) el.style.transform = transforms[i]!;
  }
}

interface Line {
  text: string;
  left: number;
  right: number;
  top: number;
  bottom: number;
}

/** 文字のノードを表示の行に分ける。折り返さないノードは1回の計測で済ませる。 */
function textLines(node: Text): Line[] {
  const doc = node.ownerDocument;
  const range = doc.createRange();
  const value = node.data;
  range.selectNodeContents(node);
  const rects = range.getClientRects();
  if (rects.length === 1 && rects[0]!.width > 0) {
    const rect = rects[0]!;
    return [{ text: value.trimEnd(), left: rect.left, right: rect.right, top: rect.top, bottom: rect.bottom }];
  }
  const lines: Line[] = [];
  let offset = 0;
  for (const char of value) {
    range.setStart(node, offset);
    range.setEnd(node, offset + char.length);
    offset += char.length;
    const rect = range.getBoundingClientRect();
    if (!(rect.width > 0)) continue;
    const line = lines.at(-1);
    if (line && Math.abs(rect.top - line.top) < rect.height / 2) {
      line.text += char;
      line.right = Math.max(line.right, rect.right);
      line.bottom = Math.max(line.bottom, rect.bottom);
    } else lines.push({ text: char, left: rect.left, right: rect.right, top: rect.top, bottom: rect.bottom });
  }
  for (const line of lines) line.text = line.text.trimEnd();
  return lines;
}

/** 文字の種類ごとの範囲で矩形が分かれるので、同じ行で続くリンクは1つの注釈にまとめる。 */
function addLink(links: PdfLink[], target: TextLink, rect: PdfLink["rect"]): void {
  const [left, bottom, right, top] = rect;
  for (const [i, link] of links.entries()) {
    const [l, b, r, t] = link.rect;
    const sameLine = Math.min(top, t) - Math.max(bottom, b) > Math.min(top - bottom, t - b) / 2;
    if (sameLink(link.target, target) && sameLine && left <= r + 1 && right >= l - 1) {
      links[i] = { target, rect: [Math.min(left, l), Math.min(bottom, b), Math.max(right, r), Math.max(top, t)] };
      return;
    }
  }
  links.push({ target, rect });
}

/** page はスライドの実寸（pt）。 */
export function collectPdfContent(root: HTMLElement, page: { width: number; height: number }): { text: PdfTextRun[]; links: PdfLink[] } {
  return withoutTransforms(root, (matrixOf) => {
    const box = root.getBoundingClientRect();
    const scale = page.width / box.width;
    /** 画面のpxからPDFのptへ。 */
    const toPage = (p: Point): Point => ({ x: (p.x - box.left) * scale, y: page.height - (p.y - box.top) * scale });
    const text: PdfTextRun[] = [];
    const add = (value: string, leftBottom: Point, rightBottom: Point, leftTop: Point) => {
      const count = [...value].length;
      if (!value.trim() || !count) return;
      const a = toPage(leftBottom),
        b = toPage(rightBottom),
        c = toPage(leftTop);
      const cx = (a.x + b.x) / 2,
        cy = (a.y + b.y) / 2;
      // スライドの外の文字は画像に写らないので、検索にも出さない。
      if (cx < 0 || cx > page.width || cy < 0 || cy > page.height) return;
      text.push({ text: value, matrix: [(b.x - a.x) / count, (b.y - a.y) / count, c.x - a.x, c.y - a.y, a.x, a.y] });
    };
    const walker = root.ownerDocument.createTreeWalker(root, 4 /* NodeFilter.SHOW_TEXT */);
    for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
      const parent = node.parentElement;
      if (!parent || !node.data.trim() || parent.closest('style, .cx-placeholder-prompt, [aria-hidden="true"]')) continue;
      const svgText = parent.closest("text") as SVGTextElement | null;
      if (svgText) {
        // グラフの文字は表示倍率と回転をSVGの行列から求める。
        const bounds = svgText.getBBox(),
          ctm = svgText.getScreenCTM();
        if (!ctm) continue;
        const map = (x: number, y: number) => new root.ownerDocument.defaultView!.DOMPoint(x, y).matrixTransform(ctm);
        add(
          svgText.textContent ?? "",
          map(bounds.x, bounds.y + bounds.height),
          map(bounds.x + bounds.width, bounds.y + bounds.height),
          map(bounds.x, bounds.y),
        );
        continue;
      }
      const matrix = matrixOf(parent);
      for (const line of textLines(node))
        add(
          line.text,
          matrix.transformPoint({ x: line.left, y: line.bottom }),
          matrix.transformPoint({ x: line.right, y: line.bottom }),
          matrix.transformPoint({ x: line.left, y: line.top }),
        );
    }
    const links: PdfLink[] = [];
    for (const el of root.querySelectorAll<HTMLElement>("[data-href], [data-slide-link]")) {
      const { href, slideLink } = el.dataset;
      const target = href === undefined ? { slideId: slideLink! } : { url: href };
      const matrix = matrixOf(el);
      for (const rect of el.getClientRects()) {
        const corners = [
          [rect.left, rect.top],
          [rect.right, rect.top],
          [rect.left, rect.bottom],
          [rect.right, rect.bottom],
        ].map(([x, y]) => toPage(matrix.transformPoint({ x: x!, y: y! })));
        const xs = corners.map((p) => p.x),
          ys = corners.map((p) => p.y);
        addLink(links, target, [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]);
      }
    }
    return { text, links };
  });
}

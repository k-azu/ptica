import type { PdfTextItem } from "./compare.ts";

export interface TextAnchor {
  slideId: string;
  elementId: string;
  /** ボックス内で探す文字列。PDF が実際に保持する境界だけを測る。 */
  text: string;
  occurrence?: number;
  edge: "start" | "end";
}

/** The radicals that share a glyph with a common character in Yu Gothic, Yu Mincho and Meiryo. A PDF knows only the glyph. */
const CHARACTER_OF_RADICAL: Record<string, string> = {
  "⺠": "民",
  "⻁": "虎",
  "⻄": "西",
  "⻑": "長",
  "⻘": "青",
  "⻤": "鬼",
  "⻨": "麦",
  "⻩": "黄",
  "⻫": "斉",
  "⻭": "歯",
  "⻯": "竜",
  "⻲": "亀",
};

/**
 * Text as compared between two PDFs. NFKC maps most compatibility characters. The rest are CJK radicals that the PDFs of Chromium and
 * PowerPoint have in place of the characters. Whitespace is split differently and is checked by position and width instead.
 */
export const normalize = (text: string) =>
  text
    .normalize("NFKC")
    .replace(/[\u2e80-\u2eff]/gu, (radical) => CHARACTER_OF_RADICAL[radical] ?? radical)
    .replace(/\s+/gu, "");

function locate(items: PdfTextItem[], anchor: TextAnchor): { x: number; y: number } | null {
  const text = items.map((i) => normalize(i.text)).join("");
  const target = normalize(anchor.text);
  if (!target || !Number.isInteger(anchor.occurrence ?? 0) || (anchor.occurrence ?? 0) < 0) return null;
  let at = -1;
  for (let n = 0; n <= (anchor.occurrence ?? 0); n++) {
    at = text.indexOf(target, at + 1);
    if (at < 0) return null;
  }
  const offset = at + (anchor.edge === "end" ? target.length : 0);
  let consumed = 0;
  for (const item of items) {
    const size = normalize(item.text).length;
    if (size && offset === consumed + (anchor.edge === "end" ? size : 0)) {
      const point = { x: item.x + (anchor.edge === "end" ? item.width : 0), y: item.y };
      return Object.values(point).every(Number.isFinite) ? point : null;
    }
    consumed += size;
  }
  // PDF の文字列断片を文字数で等分すると、可変幅・カーニングを誤測定する。
  return null;
}

export function compareAnchor(ours: PdfTextItem[], reference: PdfTextItem[], anchor: TextAnchor, tolerance: number) {
  const a = locate(ours, anchor);
  const b = locate(reference, anchor);
  const dx = a && b ? a.x - b.x : null;
  const dy = a && b ? a.y - b.y : null;
  const measured = dx !== null && dy !== null;
  return {
    ...anchor,
    ours: a,
    reference: b,
    dx,
    dy,
    measured,
    passed: measured && Math.max(Math.abs(dx), Math.abs(dy)) <= tolerance,
    issue: !measured
      ? "指定した文字境界を PDF から直接取得できません"
      : Math.max(Math.abs(dx), Math.abs(dy)) > tolerance
        ? "文字境界の位置差が許容値を超えました"
        : null,
  };
}

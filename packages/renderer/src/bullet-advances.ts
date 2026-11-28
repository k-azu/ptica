import { characterWidth } from "./metrics.ts";

const graphemes = new Intl.Segmenter("ja", { granularity: "grapheme" });

/**
 * PowerPointのPNGで1文字ずつ計測した字送りは1/8pt単位。文書の字間・位置は変更せず、
 * ブラウザの小数字幅との差だけを描画に反映する。長い番号と折り返し境界で誤差が累積するのを防ぐ。
 */
export function quantizedTextAdvance(widths: readonly number[], shaped: number, step: number): number {
  const raw = widths.reduce((sum, width) => sum + width, 0);
  const rounded = widths.reduce((sum, width) => sum + Math.round(width / step) * step, 0);
  return rounded + Math.round((shaped - raw) / step) * step;
}

export function alignBulletAdvances(paragraph: HTMLElement): void {
  const marker = paragraph.querySelector<HTMLElement>(".cx-bullet");
  const step = Number(paragraph.dataset.advanceStep);
  if (!marker || !Number.isFinite(step) || step <= 0) return;
  const doc = paragraph.ownerDocument;
  const measure = (element: HTMLElement, run: HTMLElement, text: string) =>
    characterWidth(
      doc,
      `${run.style.fontStyle || "normal"} ${run.style.fontWeight || "400"} ${run.style.fontSize} ${element.style.fontFamily || marker.style.fontFamily}`,
      text,
      element.style.fontKerning === "none" ? "none" : "normal",
    );
  if (marker.dataset.number !== undefined) {
    for (const node of [...marker.childNodes])
      if (node.nodeType === 3) {
        const fragment = doc.createDocumentFragment();
        for (const char of node.textContent ?? "") {
          const span = doc.createElement("span");
          span.dataset.advanceCharacter = "";
          span.textContent = char;
          fragment.append(span);
        }
        node.replaceWith(fragment);
      }
    for (const char of marker.querySelectorAll<HTMLElement>("[data-advance-character]")) {
      const width = measure(marker, marker, char.textContent ?? "");
      if (width !== undefined) char.style.letterSpacing = `${Math.round(width / step) * step - width}px`;
    }
  }
  for (const span of paragraph.querySelectorAll<HTMLElement>("[data-advance]")) {
    const run = span.closest<HTMLElement>(".cx-run")!;
    if (run.hasAttribute("data-end")) continue;
    for (const node of [...span.childNodes])
      if (node.nodeType === 3) {
        const fragment = doc.createDocumentFragment();
        for (const text of node.textContent?.match(/\s+|\S+/gu) ?? []) {
          const word = doc.createElement("span");
          word.dataset.advanceWord = "";
          word.textContent = text;
          fragment.append(word);
        }
        node.replaceWith(fragment);
      }
    const words = [...span.querySelectorAll<HTMLElement>("[data-advance-word]")];
    for (const [index, word] of words.entries()) {
      const text = word.textContent ?? "";
      const widths = [...graphemes.segment(text)].map(({ segment }) => measure(span, run, segment));
      const shaped = measure(span, run, text);
      if (!text || shaped === undefined || widths.some((width) => width === undefined)) continue;
      let advance = quantizedTextAdvance(widths as number[], shaped, step);
      // 字間を指定するとブラウザは空白の前後をカーニングしなくなる。
      // 単語内部の合字とは分けて、空白を挟む前後の字送りだけを戻す。
      if (/^\s+$/u.test(text) && index > 0 && index + 1 < words.length) {
        const before = words[index - 1]!.textContent ?? "";
        const after = words[index + 1]!.textContent ?? "";
        const whole = measure(span, run, before + text + after);
        const left = measure(span, run, before);
        const right = measure(span, run, after);
        if (whole !== undefined && left !== undefined && right !== undefined)
          advance += Math.round((whole - left - shaped - right) / step) * step;
      }
      word.style.letterSpacing = `${(parseFloat(run.style.letterSpacing) || 0) + (advance - shaped) / widths.length}px`;
    }
  }
}

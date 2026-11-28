import { type FontMetricsProvider, fontLineHeight, verticalAdvance } from "./metrics.ts";
import { cssFontFamily } from "./style.ts";

interface StackedRun {
  family: string;
  size: number;
  spacing: number;
  weight: string;
  style: string;
  sample: string;
}

const providers = new WeakMap<HTMLElement, FontMetricsProvider>();
const graphemes = new Intl.Segmenter("und", { granularity: "grapheme" });

export function markStackedRun(span: HTMLElement, run: Omit<StackedRun, "sample">, text: string): void {
  if (!text || text === "\u200b") return;
  span.dataset.stackedRun = JSON.stringify({ ...run, sample: graphemes.segment(text)[Symbol.iterator]().next().value!.segment });
}

/** 元の文字列と字間を保ち、再計測時にも余白を加算しない。 */
export function updateStackedText(p: HTMLElement, provider?: FontMetricsProvider): void {
  if (provider) providers.set(p, provider);
  let column = 0;
  for (const span of p.querySelectorAll<HTMLElement>("[data-stacked-run]")) {
    const run = JSON.parse(span.dataset.stackedRun!) as StackedRun;
    // PowerPointの縦積みは通常行高の7/6。複数フォントの文字枠をCOMと直接PNGで照合した。
    const advance = (run.size * fontLineHeight(p.ownerDocument, run.family, providers.get(p)) * 7) / 6;
    const font = `${run.style} ${run.weight} ${run.size}px ${cssFontFamily(run.family)}`;
    const gap = advance - verticalAdvance(p.ownerDocument, font, run.sample, run.size);
    span.style.letterSpacing = `${run.spacing + gap}px`;
    span.style.position = "relative";
    span.style.top = `${gap / 2}px`;
    column = Math.max(column, advance);
  }
  // 列幅は最大の文字枠。本文の割合行間を文字送りへ重ねて掛けない。
  if (column) p.style.lineHeight = `${column}px`;
}

// 行の基準線を、フォントの寸法から計算する。段落ごとに DOM のレイアウトを測らない。
//
// PowerPoint（Windows）は、フォントの OS/2 の usWin の上下の高さ A・D（em 単位）で行を組む。
// 通常行高 N=1.2s 内の基準線は N·A/(A+D)。行高の増減には (H−N)×0.75 を加える。
// 通常行より広い指定行間・固定行間では H×0.75 を上限とする。
// 狭い割合行間では通常行からの短縮量に合わせて余剰を減らす（PowerPoint参照288条件）。
// Windows のブラウザは、Canvas の fontBoundingBoxAscent / Descent に usWin の値を報告するので、既定ではそれを使う。
import { fontCaches } from "./font-caches.ts";
import { cssFontFamily, LINE_HEIGHT_FACTOR } from "./style.ts";

/** em 単位の上下の高さ（descent は正の値）。 */
export interface FontMetrics {
  ascent: number;
  descent: number;
  /** フォントに定義された行間余白（em）。省略時はブラウザの通常行高から求める。 */
  lineGap?: number;
  /** 縦積みの文字枠に使う通常行高（em）。省略時は上下の高さの和を使う。 */
  lineHeight?: number;
}

/** フォント名から寸法を返す。分からなければ undefined（ブラウザが報告する寸法を使う）。 */
export type FontMetricsProvider = (family: string) => FontMetrics | undefined;

/** Text of one size (px) and font. */
export interface Glyph {
  size: number;
  family: string;
}

/** 基準線の計算に必要な、段落の値（px）。 */
export interface BaselineInput {
  /** The vertical alignment of text in its line, when it is not the baseline. */
  fontAlign?: "top" | "middle" | "bottom";
  /** DiagramMLの文字配置。通常のテキスト枠へ行間余白を加えない。 */
  diagram?: boolean;
  /** 段落（行高の下限を決める strut）の文字サイズとフォント、CSS の line-height。 */
  strutSize: number;
  strutFamily: string;
  lineHeight: string;
  /** 段落の中で最も大きい文字のサイズと、その字形のフォント。 */
  size: number;
  glyphFamily: string;
  /** 横倒しの縦書きで、同じ最大文字サイズに混在するフォント。 */
  glyphFamilies?: string[];
  writingMode?: "sideways-rl" | "sideways-lr";
  /** 行の高さ（px）。 */
  height: number;
}

/** 計測用の Canvas は文書ごとに1つを使い回す。null は Canvas のない環境。 */
const contexts = new WeakMap<Document, CanvasRenderingContext2D | null>();

function canvasContext(doc: Document): CanvasRenderingContext2D | null {
  if (!contexts.has(doc)) {
    let ctx: CanvasRenderingContext2D | null = null;
    try {
      ctx = doc.createElement("canvas").getContext("2d");
    } catch {
      // Canvas のない環境（テスト用の DOM など）
    }
    contexts.set(doc, ctx);
  }
  return contexts.get(doc) ?? null;
}

/**
 * 文字の前進幅（px）。font は CSS の font の値（スタイル・太さ・大きさ・フォント）。組ごとに覚える。
 * Canvas がなければ undefined（呼び出し側がレイアウトで測る）。
 */
export function characterWidth(
  doc: Document,
  font: string,
  text: string,
  kerning: "auto" | "normal" | "none" = "auto",
): number | undefined {
  const cache = fontCaches(doc).widths;
  const key = `${font}|${kerning}|${text}`;
  if (!cache.has(key)) {
    let value: number | null = null;
    const ctx = canvasContext(doc);
    if (ctx) {
      ctx.font = font;
      ctx.fontKerning = kerning;
      value = ctx.measureText(text).width;
    }
    cache.set(key, value);
  }
  return cache.get(key) ?? undefined;
}

function browserMetrics(doc: Document, family: string): FontMetrics | undefined {
  const cache = fontCaches(doc).metrics;
  if (!cache.has(family)) {
    let value: FontMetrics | null = null;
    // Canvas のない環境（テスト用の DOM など）では寸法を使わない。
    const ctx = canvasContext(doc);
    if (ctx) {
      // 指定のフォントがなければ、代わりに表示されるフォントの寸法になる（表示と一致する）。
      ctx.font = `1000px ${cssFontFamily(family)}`;
      const m = ctx.measureText("Mg");
      if (Number.isFinite(m.fontBoundingBoxAscent) && m.fontBoundingBoxAscent > 0) {
        value = { ascent: m.fontBoundingBoxAscent / 1000, descent: m.fontBoundingBoxDescent / 1000 };
        if (doc.body) {
          const probe = doc.createElement("div");
          Object.assign(probe.style, {
            position: "fixed",
            visibility: "hidden",
            font: `1000px ${cssFontFamily(family)}`,
            lineHeight: "normal",
          });
          probe.textContent = "Mg";
          doc.body.append(probe);
          const height = probe.getBoundingClientRect().height;
          probe.remove();
          if (height > 0) {
            value.lineHeight = height / 1000;
            value.lineGap = Math.max(0, height / 1000 - value.ascent - value.descent);
          }
        }
      }
    }
    cache.set(family, value);
  }
  return cache.get(family) ?? undefined;
}

/** 通常行高へのフォント固有の余白。名前ではなくフォントの寸法に従う。 */
export function fontLineGap(doc: Document, family: string, provider?: FontMetricsProvider): number {
  return provider?.(family)?.lineGap ?? browserMetrics(doc, family)?.lineGap ?? 0;
}

/** 縦積みの通常行高。指定がない環境では、そのブラウザで表示するフォントの寸法を使う。 */
export function fontLineHeight(doc: Document, family: string, provider?: FontMetricsProvider): number {
  const metrics = provider?.(family) ?? browserMetrics(doc, family);
  return metrics ? (metrics.lineHeight ?? metrics.ascent + metrics.descent) : 1;
}

/** uprightの文字送りは、欧文の字形枠とCJKの縦メトリクスで異なる。補正前の1書記素を測る。 */
export function verticalAdvance(doc: Document, font: string, text: string, fallback: number): number {
  const cache = fontCaches(doc).vertical;
  const key = `${font}|${text}`;
  const cached = cache.get(key);
  if (cached !== undefined) return cached;
  if (!doc.body) return fallback;
  const probe = doc.createElement("span");
  Object.assign(probe.style, {
    position: "fixed",
    visibility: "hidden",
    font,
    lineHeight: "0",
    letterSpacing: "0",
    writingMode: "vertical-lr",
    textOrientation: "upright",
    whiteSpace: "pre",
  });
  probe.textContent = text;
  doc.body.append(probe);
  const range = doc.createRange();
  range.selectNodeContents(probe);
  const height = range.getBoundingClientRect().height;
  probe.remove();
  if (height > 0) cache.set(key, height);
  return height > 0 ? height : fallback;
}

/**
 * ブラウザが置く基準線の位置（行の上端から、px）。段落と同じ条件の小さな要素で測り、条件の組ごとに覚える。
 * ブラウザは上下の高さを整数の px に丸めて行を組むので、計算では求めず実際に測る。
 */
function nativeBaseline(doc: Document, input: BaselineInput): number | undefined {
  const key = `${input.strutFamily}|${input.strutSize}|${input.lineHeight}|${input.size}|${input.writingMode ?? "horizontal-tb"}`;
  const cache = fontCaches(doc).baselines;
  if (!cache.has(key)) {
    let value: number | null = null;
    if (doc.body) {
      const probe = doc.createElement("div");
      Object.assign(probe.style, {
        position: "fixed",
        visibility: "hidden",
        left: "0",
        top: "0",
        fontFamily: cssFontFamily(input.strutFamily),
        fontSize: `${input.strutSize}px`,
        lineHeight: input.lineHeight,
        whiteSpace: "pre",
        writingMode: input.writingMode ?? "horizontal-tb",
      } satisfies Partial<CSSStyleDeclaration>);
      const run = doc.createElement("span");
      run.style.fontSize = `${input.size}px`;
      const marker = doc.createElement("span");
      Object.assign(marker.style, { display: "inline-block", width: "0", height: "0" });
      run.append(marker, "あ");
      probe.append(run);
      doc.body.append(probe);
      const top = probe.getBoundingClientRect();
      if (top.height > 0) {
        const point = marker.getBoundingClientRect();
        value =
          input.writingMode === "sideways-rl"
            ? top.right - point.right
            : input.writingMode === "sideways-lr"
              ? point.left - top.left
              : point.top - top.top;
      }
      probe.remove();
    }
    cache.set(key, value);
  }
  return cache.get(key) ?? undefined;
}

/**
 * How far the baseline of text is below the point of its line that `fontAlign` aligns, in em of the text. The line box is
 * the usWin ascent and descent. PowerPoint moves text aligned to the bottom only half of its descent.
 */
function baselineBelowAlignment(fontAlign: NonNullable<BaselineInput["fontAlign"]>, { ascent, descent }: FontMetrics): number {
  return fontAlign === "top" ? ascent : fontAlign === "middle" ? (ascent - descent) / 2 : -descent / 2;
}

/**
 * The baseline of the largest text of a line, in px from the top of the line. The rules for `fontAlign` come from the PDF
 * of PowerPoint 16 for three fonts and line spacings from 80% to 200% and of 12 pt and 30 pt: space above the natural line
 * height all goes over text aligned to the top or the middle, and a smaller height takes 3/4 of the difference away there.
 */
export function lineBaseline(input: Pick<BaselineInput, "fontAlign" | "size" | "height" | "lineHeight">, metrics: FontMetrics): number {
  const { fontAlign, size, height } = input;
  const { ascent: a, descent: d } = metrics;
  const natural = size * LINE_HEIGHT_FACTOR;
  const extra = height - natural;
  const naturalBaseline = (natural * a) / (a + d);
  if (fontAlign) {
    const point =
      fontAlign === "bottom"
        ? extra > 0
          ? height * 0.75
          : (naturalBaseline + natural) / 2 + extra
        : (fontAlign === "middle" ? natural / 2 : 0) + (extra > 0 ? extra : extra * 0.75);
    return point + size * baselineBelowAlignment(fontAlign, metrics);
  }
  const surplus = Math.max(0, naturalBaseline - natural * 0.75);
  const reduction = input.lineHeight.endsWith("px") || extra > 0 ? surplus : Math.min(surplus, -extra / 4);
  return naturalBaseline + extra * 0.75 - reduction;
}

/** How far to raise `glyph` over the baseline of `largest`, the largest text of its line, in px. */
export function alignmentRaise(
  doc: Document,
  fontAlign: NonNullable<BaselineInput["fontAlign"]>,
  glyph: Glyph,
  largest: Glyph,
  provider?: FontMetricsProvider,
): number {
  const below = ({ size, family }: Glyph) => {
    const metrics = provider?.(family) ?? browserMetrics(doc, family);
    return metrics && size * baselineBelowAlignment(fontAlign, metrics);
  };
  const own = below(glyph);
  const line = below(largest);
  return own === undefined || line === undefined ? 0 : line - own;
}

/** 字形を上下にずらす量（px）。 */
export function baselineOffset(doc: Document, input: BaselineInput, provider?: FontMetricsProvider): number {
  const metrics = (input.glyphFamilies?.length ? input.glyphFamilies : [input.glyphFamily])
    .map((family) => provider?.(family) ?? browserMetrics(doc, family))
    .filter((value): value is FontMetrics => value !== undefined)
    .reduce<FontMetrics | undefined>(
      (largest, value) => (!largest || value.ascent + value.descent > largest.ascent + largest.descent ? value : largest),
      undefined,
    );
  const native = metrics && nativeBaseline(doc, input);
  // 寸法かレイアウトが分からなければ、行高の差だけを共通に補正する。
  if (!metrics || native === undefined) return (input.height - input.size * LINE_HEIGHT_FACTOR) / 4;
  return lineBaseline(input, metrics) - native;
}

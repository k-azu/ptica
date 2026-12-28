// テキストを DOM で描く。PowerPointの意味（余白・行間・箇条書き）を CSS で近似する。
import {
  type Bullet,
  bulletNumbers,
  type Deck,
  EMU_PER_POINT,
  type ImageAsset,
  isVerticalText,
  type Paragraph,
  resolvedTextBody,
  type Spacing,
  type TextBody,
  type TextStyle,
  type Theme,
} from "@ptica/core/engine";
import { alignParagraphs, type LineAlign, type ParagraphAlignment, updateBaseline } from "./alignment.ts";
import type { BaselineInput, FontMetricsProvider, Glyph } from "./metrics.ts";
import { markStackedRun, updateStackedText } from "./stacked-text.ts";
import { cssColor, cssFontFamily, fontName, KERNING_MIN_SIZE, LINE_HEIGHT_FACTOR, splitByScript } from "./style.ts";
import type { Units } from "./units.ts";

export interface TextContext {
  doc: Document;
  units: Units;
  theme: Theme;
  strictFirstAndLastChars?: boolean;
  fontMetrics?: FontMetricsProvider;
  /** DiagramMLの本文は、通常のテキスト枠と異なりフォントの行間余白も使う。 */
  diagramText?: boolean;
  stackedText?: boolean;
  bulletImage?: (assetId: string) => { url: string; ratio: number } | undefined;
  /**
   * 段落の横揃えの計測を後でまとめて行うときの置き場所。指定すると renderTextBody は計測せずに段落を加える。
   * 利用側は描画した本文を使う前に alignParagraphs へ渡す。省略すると本文ごとにまとめて測る。
   */
  alignmentQueue?: ParagraphAlignment[];
}

/**
 * The context to draw the text of the deck with, in the theme of the deck unless options give the theme of a slide. A
 * bullet image without resolveAssetUrl keeps its proportions and shows nothing, which is enough to measure text.
 */
export function textContext(
  doc: Document,
  deck: Deck,
  units: Units,
  options: {
    theme?: Theme;
    fontMetrics?: FontMetricsProvider | undefined;
    resolveAssetUrl?: ((asset: ImageAsset) => string) | undefined;
  } = {},
): TextContext {
  return {
    doc,
    units,
    theme: options.theme ?? deck.theme,
    strictFirstAndLastChars: deck.strictFirstAndLastChars ?? true,
    bulletImage: (id) => {
      const asset = deck.assets.find((a) => a.id === id);
      const url = asset && options.resolveAssetUrl?.(asset);
      return asset ? { url: url ?? "", ratio: asset.pixelHeight > 0 ? asset.pixelWidth / asset.pixelHeight : 1 } : undefined;
    },
    ...(options.fontMetrics ? { fontMetrics: options.fontMetrics } : {}),
  };
}

const ANCHOR = { top: "flex-start", middle: "center", bottom: "flex-end" } as const;

export function renderTextBody(body: TextBody, ctx: TextContext, width: number, height = width): HTMLElement {
  body = resolvedTextBody(body);
  const { doc, units } = ctx;
  const box = doc.createElement("div");
  box.className = "cx-text";
  const i = body.insets;
  const vertical = isVerticalText(body);
  if (body.vertical === "wordArtVert" || body.vertical === "wordArtVertRtl") ctx = { ...ctx, stackedText: true };
  const mode = {
    horz: "horizontal-tb",
    eaVert: "vertical-rl",
    vert: "sideways-rl",
    vert270: "sideways-lr",
    wordArtVert: "vertical-lr",
    wordArtVertRtl: "vertical-rl",
    mongolianVert: "vertical-lr",
  }[body.vertical ?? "horz"];
  Object.assign(box.style, {
    position: "absolute",
    inset: "0",
    boxSizing: "border-box",
    padding: `${units.px(i.top)}px ${units.px(i.right)}px ${units.px(i.bottom)}px ${units.px(i.left)}px`,
    display: "flex",
    flexDirection: "column",
    justifyContent: ANCHOR[body.anchor],
    overflow: "visible",
    writingMode: mode,
    textOrientation: body.vertical === "wordArtVert" || body.vertical === "wordArtVertRtl" ? "upright" : "mixed",
  } satisfies Partial<CSSStyleDeclaration>);

  const numbers = bulletNumbers(body.paragraphs);
  const queue = ctx.alignmentQueue ?? [];
  const paragraphWidth = vertical ? height - units.px(i.top + i.bottom) : width - units.px(i.left + i.right);
  for (const [index, p] of body.paragraphs.entries()) {
    const paragraph = renderParagraph(p, index, numbers[index], body, ctx, paragraphWidth, mode);
    queue.push({ paragraph, width: paragraphWidth });
    box.append(paragraph);
  }
  if (!ctx.alignmentQueue) alignParagraphs(queue);
  return box;
}

function renderParagraph(
  p: Paragraph,
  index: number,
  number: string | undefined,
  body: TextBody,
  ctx: TextContext,
  width: number,
  writingMode: string,
): HTMLElement {
  const { doc, units } = ctx;
  const { wrap } = body;
  const vertical = isVerticalText(body);
  const el = doc.createElement("div");
  el.className = "cx-p";
  el.dataset.paragraph = String(index);
  el.dataset.tabs = JSON.stringify({
    step: units.px(p.defaultTabSize ?? 457200),
    stops: p.tabs?.map((t) => ({ ...t, position: units.px(t.position) })),
  });
  const firstStyle = p.inlines[0]?.style ?? p.endStyle;
  const endStyle = lineEndStyle(p);
  const strutSize = paragraphStrutSize(p);
  // PowerPoint moves the left margin up to the next 1/8 pt, which decides whether another character fits on a line.
  const advanceStep = EMU_PER_POINT / 8,
    marginLeft = Math.ceil(p.marginLeft / advanceStep) * advanceStep;
  el.dataset.advanceStep = String(units.px(advanceStep));
  Object.assign(el.style, {
    margin: "0",
    // 埋め込み先の全体CSSがborder-boxでも、左余白で本文の行幅を二重に狭めない。
    boxSizing: "content-box",
    // 小さい文字だけの後続行を先頭の大きい文字で広げない。各ランがその行の高さを決める。
    fontSize: `${units.centiPoint(strutSize)}px`,
    fontFamily: cssFontFamily(fontName(firstStyle.fonts.eastAsian, "eastAsian", ctx.theme)),
    textAlign: p.align,
    // PowerPoint draws proportional Japanese fonts slightly wider than the browser does, which this allowance makes up for. It also
    // wraps a line that fills the width exactly, which PowerPoint does not, so paragraphs with a bullet go without it.
    [vertical ? "height" : "width"]: `${Math.max(0, width - units.px(marginLeft) - (wrap && p.bullet.kind === "none" ? 0.125 : 0))}px`,
    [vertical ? "paddingInlineStart" : "paddingLeft"]: `${units.px(marginLeft)}px`,
    // 箇条書きの記号は左余白内に置く。ぶら下げ幅自体は保持する（PowerPointのPNGで確認）。
    textIndent: `${units.px(p.bullet.kind === "none" ? p.indent : Math.max(-marginLeft, Math.min(0, p.indent)))}px`,
    lineHeight: lineHeight(p.lineSpacing, units),
    // 本文の端の余白はOOXMLのspcFirstLastParaに従う。段落の値は変更せず、移動後にも適用する。
    [vertical ? "marginBlockStart" : "marginTop"]:
      index === 0 && !body.paragraphSpacingAtEdges ? "0px" : spacing(p.spaceBefore, firstStyle, units),
    [vertical ? "marginBlockEnd" : "marginBottom"]:
      index === body.paragraphs.length - 1 && !body.paragraphSpacingAtEdges ? "0px" : spacing(p.spaceAfter, p.endStyle, units),
    whiteSpace: wrap ? "pre-wrap" : "pre",
    overflowWrap: "break-word",
    // 文書の禁則設定に従う。句読点のぶら下げは別に処理する。
    lineBreak: ctx.strictFirstAndLastChars === false ? "loose" : "strict",
    wordBreak: p.latinLineBreak ? "break-all" : "normal",
    writingMode,
    textOrientation: body.vertical === "wordArtVert" || body.vertical === "wordArtVertRtl" ? "upright" : "mixed",
    flexShrink: vertical ? "0" : "1",
  } satisfies Partial<CSSStyleDeclaration>);
  // PowerPoint は全角の約物を詰めない。Chrome の既定（normal）は「（、。）」のような連続を詰めるため、詰めないようにする。
  // lib.dom の型にまだないプロパティなので setProperty で指定する。
  el.style.setProperty("text-spacing-trim", "space-all");

  const bullet = bulletText(p.bullet, number);
  if (bullet !== undefined) {
    const marker = renderBullet(p, bullet, ctx);
    if (vertical) {
      marker.style.minHeight = marker.style.minWidth;
      marker.style.minWidth = "";
    }
    el.append(marker);
  }
  let lineHasText = false;
  for (const [i, inline] of p.inlines.entries()) {
    if (inline.type === "break") {
      const span = doc.createElement("span");
      const br = doc.createElement("br");
      // 本文のある行はランの書式で高さを決める。空行だけは改行自身の書式を使う。
      span.style.fontSize = `${units.centiPoint(lineHasText && p.lineSpacing.kind === "percent" ? 0 : inline.style.size)}px`;
      span.append(br);
      el.append(span);
      lineHasText = false;
    } else {
      el.append(renderRun(inline.text, inline.style, ctx, nextChar(p, i), p.latinLineBreak, alignedLine(p, i, ctx)));
      lineHasText ||= inline.text.length > 0;
    }
  }
  if (p.align === "right" || p.align === "center") {
    // pre-wrapの末尾空白を右・中央揃えの幅に含めない。文字ノードは残し、編集位置を維持する。
    const walker = doc.createTreeWalker(el, 4);
    const texts: Text[] = [];
    while (walker.nextNode()) texts.push(walker.currentNode as Text);
    if (texts.some((t) => /[^ ]/u.test(t.data)))
      for (const text of texts.reverse()) {
        const match = text.data.match(/ +$/u);
        if (!match) break;
        const start = text.length - match[0].length;
        const tail = text.splitText(start);
        const space = doc.createElement("span");
        space.style.whiteSpace = "normal";
        tail.replaceWith(space);
        space.append(tail);
        if (start) break;
      }
  }
  // 空行には段落末書式を使い、本文のある最終行には入力予定の書式で余分な高さを足さない。
  // 行末空白の後に文字を置くと、ぶら下がるはずの空白に続いて余分な行ができる。
  // この場合のカーソルは本文の空白に置ける。空段落・明示改行後には高さ確保用の文字を残す。
  const last = p.inlines.findLast((inline) => inline.type === "break" || inline.text.length > 0);
  const trailingSpace = last?.type === "text" && /[ \u3000]$/u.test(last.text);
  const end = renderRun(trailingSpace ? "" : "​", endStyle, ctx);
  end.dataset.end = "";
  el.append(end);
  // 字形を描いた後に移動し、基準線の小数pxが文字描画時に丸められるのを防ぐ。段落の行高は動かさない。
  const lines = doc.createElement("div");
  lines.className = "cx-lines";
  if (!vertical) lines.style.transform = "translateY(var(--cx-baseline-offset, 0px))";
  lines.append(...el.childNodes);
  el.append(lines);
  el.dataset.layoutWidth = String(width);
  if (!vertical || writingMode === "sideways-rl" || writingMode === "sideways-lr") {
    const baseline = baselineInput(p, ctx);
    if (writingMode === "sideways-rl" || writingMode === "sideways-lr") {
      baseline.writingMode = writingMode;
      // 欧文と和文の混在でも先頭の書体に固定せず、最大の文字枠で基準線を決める。
      baseline.glyphFamilies = [
        ...new Set(
          p.inlines.flatMap((inline) =>
            inline.type === "text" && units.centiPoint(glyphSize(inline.style)) === baseline.size
              ? splitByScript(inline.text).map((segment) => fontName(inline.style.fonts[segment.script], segment.script, ctx.theme))
              : [],
          ),
        ),
      ];
      lines.style.transform = `translateX(calc(var(--cx-baseline-offset, 0px) * ${writingMode === "sideways-rl" ? -1 : 1}))`;
    }
    el.dataset.baseline = JSON.stringify(baseline);
    updateBaseline(el, baseline, ctx.fontMetrics);
  }
  if (ctx.stackedText) updateStackedText(el, ctx.fontMetrics);
  return el;
}

function lineEndStyle(p: Paragraph): TextStyle {
  const last = p.inlines.at(-1);
  return last?.type === "text" && last.text ? last.style : p.endStyle;
}

function paragraphStrutSize(p: Paragraph): number {
  return p.inlines.reduce((size, inline) => Math.min(size, glyphSize(inline.style)), glyphSize(lineEndStyle(p)));
}

/** PowerPoint draws superscripts and subscripts at 2/3 of their size and measures the line with that. The document keeps the size. */
function glyphSize(style: TextStyle): number {
  return style.baseline ? (style.size * 2) / 3 : style.size;
}

function largestGlyph(inlines: Paragraph["inlines"], ctx: TextContext): Glyph | undefined {
  const texts = inlines.filter((inline) => inline.type === "text").filter((inline) => inline.text);
  if (!texts.length) return undefined;
  const { text, style } = texts.reduce((a, b) => (glyphSize(b.style) > glyphSize(a.style) ? b : a));
  const script = splitByScript(text)[0]?.script ?? "latin";
  return { size: ctx.units.centiPoint(glyphSize(style)), family: fontName(style.fonts[script], script, ctx.theme) };
}

/** Text on one baseline needs no alignment of its own. */
function lineAlignment({ fontAlign }: Paragraph): BaselineInput["fontAlign"] {
  return fontAlign === "baseline" ? undefined : fontAlign;
}

/**
 * The largest text between the line breaks around an inline, when the paragraph aligns text to it. The lines of wrapped text
 * share it, since only the browser knows where they break.
 */
function alignedLine(p: Paragraph, index: number, ctx: TextContext): Glyph | undefined {
  if (!lineAlignment(p)) return undefined;
  const start = p.inlines.findLastIndex((inline, i) => i < index && inline.type === "break") + 1;
  const end = p.inlines.findIndex((inline, i) => i > index && inline.type === "break");
  return largestGlyph(p.inlines.slice(start, end < 0 ? undefined : end), ctx);
}

/** Leaves the values for updateBaseline, which knows the metrics of the fonts. */
function alignToLine(span: HTMLElement, glyph: Glyph, largest: Glyph | undefined): void {
  if (largest && (largest.size !== glyph.size || largest.family !== glyph.family))
    span.dataset.lineAlign = JSON.stringify({ glyph, largest } satisfies LineAlign);
}

/** 最大のランのフォントで基準線を計算し、空段落では段落末書式を使う。 */
function baselineInput(p: Paragraph, ctx: TextContext): BaselineInput {
  const { units, theme } = ctx;
  const first = p.inlines[0]?.style ?? p.endStyle;
  const { size, family } = largestGlyph([...p.inlines, { type: "text", text: "\u200b", style: lineEndStyle(p) }], ctx)!;
  const s = p.lineSpacing;
  const fontAlign = lineAlignment(p);
  return {
    ...(ctx.diagramText ? { diagram: true } : {}),
    ...(fontAlign ? { fontAlign } : {}),
    strutSize: units.centiPoint(paragraphStrutSize(p)),
    strutFamily: fontName(first.fonts.eastAsian, "eastAsian", theme),
    lineHeight: lineHeight(s, units),
    size,
    glyphFamily: family,
    height: s.kind === "percent" ? (s.value / 100000) * LINE_HEIGHT_FACTOR * size : units.centiPoint(s.value),
  };
}

function lineHeight(s: Spacing, units: Units): string {
  return s.kind === "percent" ? String((s.value / 100000) * LINE_HEIGHT_FACTOR) : `${units.centiPoint(s.value)}px`;
}

/** 段落の前後の間隔。割合は1行（文字サイズ × 行の倍率）に対する割合とみなす。 */
function spacing(s: Spacing, style: TextStyle, units: Units): string {
  if (s.kind === "points") return `${units.centiPoint(s.value)}px`;
  return `${(s.value / 100000) * units.centiPoint(style.size) * LINE_HEIGHT_FACTOR}px`;
}

/** i 番目のインラインの直後の文字。改行や段落の終わりなら空文字。 */
function nextChar(p: Paragraph, i: number): string {
  const next = p.inlines.slice(i + 1).find((inline) => inline.type === "break" || inline.text.length > 0);
  return next?.type === "text" ? next.text[0]! : "";
}

/**
 * next はランの直後の文字（ぶら下げの判定に使う）。
 */
function renderRun(text: string, style: TextStyle, ctx: TextContext, next = "", latinLineBreak = false, largest?: Glyph): HTMLElement {
  const { doc, units, theme } = ctx;
  const run = doc.createElement("span");
  run.className = "cx-run";
  run.lang = style.lang;
  // SVG内のXHTMLでも、言語に応じた大文字変換と字形を使う。
  run.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:lang", style.lang);
  if (text.includes("\t")) {
    for (const [index, segment] of text.split("\t").entries()) {
      if (index) {
        const tab = doc.createElement("span");
        tab.dataset.tab = "";
        tab.textContent = "\t";
        Object.assign(tab.style, {
          display: "inline-block",
          width: "0px",
          height: "0px",
          lineHeight: "0",
          whiteSpace: "pre",
          overflow: "hidden",
          verticalAlign: "baseline",
        });
        run.append(tab);
      }
      if (segment) run.append(renderRun(segment, style, ctx, next, latinLineBreak, largest));
    }
    return run;
  }
  const renderedSize = units.centiPoint(glyphSize(style));
  const decorations = [style.underline !== "none" ? "underline" : "", style.strike ? "line-through" : ""].filter(Boolean);
  Object.assign(run.style, {
    fontSize: `${renderedSize}px`,
    fontWeight: style.bold ? "700" : "400",
    fontStyle: style.italic ? "italic" : "normal",
    textTransform: style.caps === "all" ? "uppercase" : "none",
    fontVariantCaps: "normal",
    textDecorationLine: decorations.join(" ") || "none",
    textDecorationStyle: style.underline === "double" ? "double" : "solid",
    letterSpacing: `${units.centiPoint(style.characterSpacing)}px`,
    color: cssColor(style.color, theme),
    verticalAlign: style.baseline ? `${(style.baseline / 100000) * units.centiPoint(style.size)}px` : "baseline",
    // PowerPoint makes no room in the line for a shifted run. The line of the paragraph is high enough for it.
    ...(style.baseline ? { lineHeight: "0" } : {}),
  } satisfies Partial<CSSStyleDeclaration>);
  if (style.link && "url" in style.link) run.dataset.href = style.link.url;
  else if (style.link) run.dataset.slideLink = style.link.slideId;
  // 欧文と東アジア言語で、別々のフォントを使う（PowerPointの latin / ea）。
  const segments = splitByScript(text);
  for (const [i, segment] of segments.entries()) {
    const span = doc.createElement("span");
    if (segment.script === "latin") span.dataset.advance = "";
    // フォントごとの ascent/descent を行高に足し合わせない。行高は段落と親ランが担う。
    span.style.lineHeight = "0";
    // 欧文の途中改行が許可されたURLでは、スラッシュの直前でも折り返せる。和文の禁則は維持する。
    if (latinLineBreak && segment.script === "latin") span.style.lineBreak = "anywhere";
    const family = fontName(style.fonts[segment.script], segment.script, theme);
    span.style.fontFamily = cssFontFamily(family);
    alignToLine(span, { size: renderedSize, family }, largest);
    const kerning = style.kerning ?? KERNING_MIN_SIZE;
    span.style.fontKerning = segment.script === "latin" && kerning > 0 && style.size >= kerning ? "normal" : "none";
    if (ctx.stackedText) {
      markStackedRun(
        span,
        {
          family,
          size: renderedSize,
          spacing: units.centiPoint(style.characterSpacing),
          weight: run.style.fontWeight,
          style: run.style.fontStyle,
        },
        segment.text,
      );
    }
    if ((segment.script === "eastAsian" || segment.text.endsWith(".")) && !ctx.stackedText) {
      appendHanging(span, segment.text, segments[i + 1]?.text[0] ?? next, renderedSize, style.characterSpacing, units);
    } else if (style.caps === "small") {
      // PowerPointの小型大文字は80%の大文字。CSSのsmall-capsは書体やブラウザで縮小率が変わる。
      // 元の文字列をDOMに残し、言語別の変換と編集位置はCSSに任せる。
      for (const part of segment.text.match(/(?:\p{Ll}\p{M}*)+|(?:[^\p{Ll}\p{M}]\p{M}*)+|\p{M}+/gu) ?? []) {
        const piece = doc.createElement("span");
        if (/^\p{Ll}/u.test(part)) {
          piece.style.fontSize = "80%";
          piece.style.textTransform = "uppercase";
        }
        piece.textContent = part;
        span.append(piece);
      }
    } else {
      span.textContent = segment.text;
    }
    run.append(span);
  }
  return run;
}

/** PowerPoint が行末で枠の外にぶら下げる句読点（既定で有効）。 */
const HANGING = /[、。，．.]/u;
/** 行頭に置けない文字。直後がこれなら、句読点と分けて折り返せないので、ぶら下げない。 */
const NO_LINE_START = /[、。，．・：；！？）」』】〕〉》］｝〙〗’”ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶーゝゞヽヾ々]/u;

/**
 * 句読点のぶら下げの近似。Chrome は hanging-punctuation に対応していないため、
 * 句読点の前進幅を letter-spacing で 0 にし、直後に同じ幅の空白を置く。行の途中では幅が元に戻り、
 * 行末では空白が枠の外にはみ出す（pre-wrap の行末の空白）ので、句読点が行に収まる。
 * 段落の末尾と改行の直前は後に続く文字がないので、空白を置かない（置くと段落末の文字の前で空白があふれ、空の行ができる）。
 * 初期DOMでは1emを仮置きし、alignParagraphでフォントの実幅に置き換える。
 */
function appendHanging(span: HTMLElement, text: string, next: string, sizePx: number, characterSpacing: number, units: Units): void {
  const doc = span.ownerDocument;
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const after = text[i + 1] ?? next;
    if (!HANGING.test(text[i]!) || NO_LINE_START.test(after)) continue;
    // PowerPointのPNGでは欧文末尾のピリオドも枠外へ出る。小数点や語中のピリオドは分割しない。
    if (text[i] === "." && after !== "") continue;
    if (i > start) span.append(text.slice(start, i));
    const mark = doc.createElement("span");
    // テキストの編集で、カーソルや入力をこの中に置かないための印（position.ts）。
    mark.dataset.hangMark = "";
    mark.style.letterSpacing = `calc(${units.centiPoint(characterSpacing)}px - 1em)`;
    mark.textContent = text[i]!;
    const spacer = doc.createElement("span");
    spacer.dataset.hang = "";
    Object.assign(spacer.style, { fontSize: "0", letterSpacing: `${sizePx + units.centiPoint(characterSpacing)}px` });
    spacer.textContent = " ";
    span.append(mark);
    if (after !== "") span.append(spacer);
    start = i + 1;
  }
  if (start < text.length) span.append(text.slice(start));
}

function renderBullet(p: Paragraph, text: string, ctx: TextContext): HTMLElement {
  const { doc, units, theme } = ctx;
  const style = p.inlines[0]?.style ?? p.endStyle;
  const span = doc.createElement("span");
  span.className = "cx-bullet";
  if (p.bullet.kind === "number") span.dataset.number = "";
  const b = p.bullet;
  const size =
    b.kind !== "none" && b.sizePoints
      ? units.centiPoint(b.sizePoints)
      : units.centiPoint(style.size) * (b.kind !== "none" ? (b.size ?? 100000) / 100000 : 1);
  // 本文と同じ書体の丸・四角は和文書体で描く。明示した記号書体は維持する（PowerPointのPNGで確認）。
  const inheritedEastAsian = b.kind === "char" && /^[●○■]$/u.test(b.char);
  const explicitFont = (b.kind === "char" || b.kind === "number") && b.font;
  const font = explicitFont || (inheritedEastAsian ? style.fonts.eastAsian : style.fonts.latin);
  const family = fontName(font, !explicitFont && inheritedEastAsian ? "eastAsian" : "latin", theme);
  Object.assign(span.style, {
    display: "inline-block",
    // 記号のフォントの基準線によって本文の行間が広がることを防ぐ。
    lineHeight: "0",
    // 負の字下げ（ぶら下げ）の幅に記号を置き、本文は左余白の位置から始める。
    minWidth: `${Math.max(0, -units.px(p.indent))}px`,
    textIndent: "0",
    fontSize: `${size}px`,
    // 欧文書体にない記号は本文の和文書体を優先する。Calibriへの代替は記号の字形・幅を変えてしまう。
    fontFamily: cssFontFamily(family, [fontName(style.fonts.eastAsian, "eastAsian", theme), "Segoe UI Symbol"]),
    color: cssColor((b.kind === "char" || b.kind === "number") && b.color ? b.color : style.color, theme),
    fontWeight: style.bold ? "700" : "400",
  } satisfies Partial<CSSStyleDeclaration>);
  if (b.kind === "image") {
    const source = ctx.bulletImage?.(b.assetId);
    const img = doc.createElement("img");
    img.alt = "";
    img.draggable = false;
    if (source) img.src = source.url;
    // PowerPoint draws the picture at 2/3 of the size of the text and makes no room for a larger one.
    const extent = (size * 2) / 3;
    Object.assign(img.style, {
      width: `${extent * (source?.ratio ?? 1)}px`,
      height: `${extent}px`,
      marginBlockStart: `${-extent}px`,
      verticalAlign: "baseline",
    });
    span.append(img);
  } else {
    span.textContent = text;
    // The text of the line does not follow its bullet, not even a larger one.
    alignToLine(span, { size, family }, alignedLine(p, 0, ctx));
  }
  return span;
}

function bulletText(b: Bullet, number: string | undefined): string | undefined {
  if (b.kind === "image") return "";
  if (b.kind === "char") return b.char;
  if (b.kind === "number") return number;
  return undefined;
}

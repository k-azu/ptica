import { createParagraph, createTextStyle, type Paragraph, points, resolveColor, type TextStyle, type Theme } from "@ptica/core/app-api";
import { escapeHtml } from "@ptica/renderer/engine";

const MAX_HTML = 4 * 1024 * 1024;
const ignored = "script,style,iframe,object,embed,template,head,meta,link,noscript,svg,math";
const blocks = /^(P|DIV|H[1-6]|LI|PRE|BLOCKQUOTE|TR)$/;
const safeLink = (url: string): boolean => /^(https?:|mailto:|tel:)/i.test(url) && url.length <= 2048;

/** 外部HTMLは切り離したtemplateで読み、既知の文字書式だけを文書へ変換する。 */
export function clipboardHtmlRoot(doc: Document, html: string): DocumentFragment | undefined {
  if (!html || html.length > MAX_HTML) return;
  const template = doc.createElement("template");
  template.innerHTML = html;
  for (const node of template.content.querySelectorAll(ignored)) node.remove();
  for (const node of template.content.querySelectorAll<HTMLElement>("[hidden],[style]"))
    if (node.hidden || node.style.display === "none" || node.style.visibility === "hidden") node.remove();
  return template.content;
}

function inlineStyle(el: HTMLElement, base: TextStyle, own: string | undefined): TextStyle {
  const style = { ...base },
    css = el.style;
  if (/^(B|STRONG|TH)$/.test(el.tagName)) style.bold = true;
  if (/^(I|EM)$/.test(el.tagName)) style.italic = true;
  if (el.tagName === "U") style.underline = "single";
  if (/^(S|DEL|STRIKE)$/.test(el.tagName)) style.strike = true;
  if (css.fontWeight) style.bold = css.fontWeight === "bold" || Number(css.fontWeight) >= 600;
  if (css.fontStyle) style.italic = css.fontStyle === "italic" || css.fontStyle === "oblique";
  if (css.textTransform || css.fontVariantCaps) {
    const transform = css.textTransform || (base.caps === "all" ? "uppercase" : "none");
    const variant = css.fontVariantCaps || (base.caps === "small" ? "small-caps" : "normal");
    const caps = transform === "uppercase" ? "all" : variant === "small-caps" ? "small" : "none";
    if (caps !== "none" || base.caps !== undefined) style.caps = caps;
  }
  if (css.textDecoration.includes("underline")) style.underline = "single";
  if (css.textDecoration.includes("line-through")) style.strike = true;
  const size = /^(\d+(?:\.\d+)?)(px|pt)$/.exec(css.fontSize);
  if (size) style.size = Math.min(400000, Math.max(100, Math.round(Number(size[1]) * (size[2] === "px" ? 75 : 100))));
  const color = css.color,
    rgb = /^rgba?\(\s*(\d+)[, ]+\s*(\d+)[, ]+\s*(\d+)(?:\s*[,/]\s*1)?\s*\)$/.exec(color);
  if (rgb)
    style.color = {
      kind: "rgb",
      value: rgb
        .slice(1, 4)
        .map((v) => Math.min(255, Number(v)).toString(16).padStart(2, "0"))
        .join("")
        .toUpperCase(),
    };
  else if (/^#[0-9a-f]{6}$/i.test(color)) style.color = { kind: "rgb", value: color.slice(1).toUpperCase() };
  else if (/^#[0-9a-f]{3}$/i.test(color))
    style.color = {
      kind: "rgb",
      value: [...color.slice(1)]
        .map((v) => v + v)
        .join("")
        .toUpperCase(),
    };
  const font = css.fontFamily
    .split(",")[0]
    ?.trim()
    .replace(/^["']|["']$/g, "");
  if (font && font.length <= 128) style.fonts = { latin: { kind: "name", value: font }, eastAsian: { kind: "name", value: font } };
  if (el.tagName === "A") {
    delete style.link;
    const url = el.getAttribute("href")?.trim() ?? "";
    if (safeLink(url)) style.link = { url };
  }
  const [document, slideId] = el.dataset.pticaSlideLink?.split(" ") ?? [];
  if (document && document === own && slideId) style.link = { slideId };
  return style;
}

/** `document` names the document that takes the text. Links to slides stay when serializeClipboardHtml got the same name. */
export function parseClipboardHtml(doc: Document, html: string, base = createTextStyle(), document?: string): Paragraph[] {
  const root = clipboardHtmlRoot(doc, html);
  if (!root) return [];
  const result: Paragraph[] = [];
  let current = createParagraph([], { endStyle: base }),
    nodes = 0,
    exceeded = false;
  const flush = () => {
    result.push(current);
    current = createParagraph([], { endStyle: base });
  };
  const visit = (node: Node, style: TextStyle, depth: number, pre = false) => {
    if (++nodes > 50000 || depth > 64) {
      exceeded = true;
      return;
    }
    if (node.nodeType === 3) {
      // biome-ignore lint/suspicious/noControlCharactersInRegex: 外部の文字からXMLで使えない制御文字を取り除く。
      let text = (node.textContent ?? "").replace(/[\u0000-\u0008\u000b-\u001f\ufffe\uffff]/g, "");
      if (!pre) text = text.replace(/[\t\r\n ]+/g, " ");
      if (!current.inlines.length && !text.trim()) return;
      for (const [i, part] of text.split(/\r?\n/).entries()) {
        if (i) current.inlines.push({ type: "break", style });
        if (part) current.inlines.push({ type: "text", text: part, style });
      }
      current.endStyle = style;
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement,
      next = inlineStyle(el, style, document),
      block = blocks.test(el.tagName),
      emptyBlock = block && (el.childNodes.length === 0 || (el.childNodes.length === 1 && el.firstElementChild?.tagName === "BR"));
    if (block && current.inlines.length) flush();
    if (block) {
      const align = el.style.textAlign;
      if (align === "left" || align === "right" || align === "center" || align === "justify") current.align = align;
      if (el.tagName === "LI") {
        const list = el.parentElement;
        current.level = Math.min(8, Math.max(0, [...ancestors(el)].filter((a) => a.matches("ul,ol")).length - 1));
        current.marginLeft = points(18 * (current.level + 1));
        current.indent = -points(18);
        current.bullet =
          list?.tagName === "OL"
            ? {
                kind: "number",
                scheme: "arabicPeriod",
                startAt: Math.min(32767, Math.max(1, Math.floor(Number(list.getAttribute("start"))) || 1)),
                restart: !el.previousElementSibling,
              }
            : { kind: "char", char: "•", size: 100000 };
      }
      current.endStyle = next;
    }
    if (el.matches("td,th") && el.previousElementSibling?.matches("td,th") && current.inlines.length)
      current.inlines.push({ type: "text", text: "\t", style: next });
    if (el.tagName === "BR") current.inlines.push({ type: "break", style: next });
    else if (!emptyBlock)
      for (const child of el.childNodes)
        visit(child, next, depth + 1, pre || el.tagName === "PRE" || el.style.whiteSpace.startsWith("pre"));
    if (block && (current.inlines.length || emptyBlock)) flush();
  };
  for (const child of root.childNodes) visit(child, base, 0);
  if (current.inlines.length) flush();
  return exceeded ? [] : result;
}
function* ancestors(el: Element): Generator<Element> {
  for (let parent = el.parentElement; parent; parent = parent.parentElement) yield parent;
}

/** Whether paragraphs from the clipboard have something to read. HTML of an image alone has none. */
export const hasWords = (paragraphs: readonly Paragraph[]): boolean =>
  paragraphs.some(({ inlines }) => inlines.some((inline) => inline.type === "text" && inline.text.trim() !== ""));

export function clipboardText(paragraphs: readonly Paragraph[]): string {
  return paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");
}

/**
 * HTMLを理解するアプリには、テーマを解決した書式つき文字を渡す。
 * `document` names the document of the text, without spaces. Other documents drop the links to its slides, since theirs
 * can have the same IDs.
 */
export function serializeClipboardHtml(paragraphs: readonly Paragraph[], theme: Theme, document?: string): string {
  const counters = new Map<number, { scheme: string; value: number }>();
  return paragraphs
    .map((p) => {
      const content =
        p.inlines
          .map((i) => {
            if (i.type === "break") return "<br>";
            const s = i.style,
              font = s.fonts.latin.kind === "name" ? s.fonts.latin.value : theme.fonts[s.fonts.latin.value].latin;
            const css = `font-family:"${font.replace(/[;{}"\\]/g, "")}";font-size:${s.size / 100}pt;color:#${resolveColor(s.color, theme)};font-weight:${s.bold ? 700 : 400};font-style:${s.italic ? "italic" : "normal"};text-transform:${s.caps === "all" ? "uppercase" : "none"};font-variant-caps:${s.caps === "small" ? "small-caps" : "normal"};text-decoration:${[s.underline !== "none" ? "underline" : "", s.strike ? "line-through" : ""].filter(Boolean).join(" ") || "none"}`;
            const span = `<span style="${escapeHtml(css)}">${escapeHtml(i.text)}</span>`;
            if (!s.link) return span;
            if ("url" in s.link) return safeLink(s.link.url) ? `<a href="${escapeHtml(s.link.url)}">${span}</a>` : span;
            return document ? `<span data-ptica-slide-link="${escapeHtml(`${document} ${s.link.slideId}`)}">${span}</span>` : span;
          })
          .join("") || "<br>";
      const inner = `<p style="margin:0;white-space:pre-wrap;text-align:${p.align}">${content}</p>`;
      for (const level of counters.keys()) if (level > p.level) counters.delete(level);
      if (p.bullet.kind === "number") {
        const previous = counters.get(p.level);
        const value = previous?.scheme === p.bullet.scheme && !p.bullet.restart ? previous.value + 1 : p.bullet.startAt;
        counters.set(p.level, { scheme: p.bullet.scheme, value });
        return `<ol start="${value}"><li>${inner}</li></ol>`;
      }
      counters.delete(p.level);
      if (p.bullet.kind !== "none") return `<ul><li>${inner}</li></ul>`;
      return inner;
    })
    .join("");
}

import {
  type Bullet,
  createParagraph,
  createTextBody,
  createTextStyle,
  type Inline,
  type Paragraph,
  TEXT_VERTICAL_MODES,
  type TextBody,
  type TextStyle,
} from "@ptica/core/engine";
import { Bullet as BulletSchema } from "@ptica/core/schema";
import { FONT_ALIGN, isOneOf, isStruck, literals, PARAGRAPH_ALIGN, TAB_ALIGN, TEXT_ANCHOR, UNDERLINE } from "../enums.ts";
import { REL } from "../package.ts";
import { a, bool, nodes, number, p, percentage, placeholder, textOf } from "./helpers.ts";
import { masterPlaceholderType, type Styles } from "./styles.ts";
import type { TableTextDefaults } from "./table-style.ts";
import { expandedName, NS, type XmlNode } from "./xml.ts";

const MAX_LENGTH_EMU = 51206400;
const NUMBER_SCHEMES = literals(BulletSchema.anyOf[2].properties.scheme);
const TEXT_DIRECTIONS = new Set(TEXT_VERTICAL_MODES);

/**
 * The field that an element keeps in place of its text: the number of a slide-number placeholder, or the automatic
 * date of a date placeholder. Its text is not reported as a field converted to text.
 */
type KeptField = "slideNumber" | "date";

export function readText(
  body: XmlNode,
  chain: XmlNode[],
  styles: Styles,
  part: string,
  tableText?: TableTextDefaults,
  keptField?: KeptField,
  independentDrawing = false,
): TextBody {
  const ph = placeholder(chain.at(-1)!);
  const type = ph?.attributes.type ?? (ph ? chain.map((n) => placeholder(n)?.attributes.type).findLast(Boolean) : undefined) ?? "obj";
  const major = type === "title" || type === "ctrTitle";
  // タイトルの入力枠は titleStyle、本文と内容の入力枠（副題・画像・表なども含む）は bodyStyle、
  // 日付・フッター・番号とテキストボックスは otherStyle を使う。
  const kind = ph ? masterPlaceholderType(type) : undefined;
  const masterStyle = p(p(styles.master, "txStyles"), kind === "title" ? "titleStyle" : kind === "body" ? "bodyStyle" : "otherStyle");
  const presentationStyle = p(styles.pkg.xml(styles.pkg.presentationPart), "defaultTextStyle");
  const bodies = body.namespace === NS.drawing ? [body] : chain.map((n) => p(n, "txBody")).filter((n): n is XmlNode => !!n);
  const bodyAttrs = Object.assign({}, ...bodies.map((n) => a(n, "bodyPr")?.attributes)) as Record<string, string>;
  const base = createTextStyle({
    kerning: 0,
    color: { kind: "rgb", value: "000000" },
    fonts: { latin: styles.font(undefined, false, major), eastAsian: styles.font(undefined, true, major) },
  });
  for (const node of chain) {
    const fontRef = a(p(node, "style"), "fontRef");
    if (fontRef) {
      base.color = styles.color(fontRef);
      const ref = fontRef.attributes.idx === "major";
      base.fonts = { latin: styles.font(undefined, false, ref), eastAsian: styles.font(undefined, true, ref) };
    }
  }
  const clampAttr = (value: number, min: number, max: number): number => {
    const clamped = Math.max(min, Math.min(max, value));
    if (clamped !== value) styles.warn("invalid-text-value", "Clamped an out-of-range text attribute.");
    return clamped;
  };
  const applyStyle = (style: TextStyle, node: XmlNode | undefined): TextStyle => {
    if (!node) return style;
    const attr = node.attributes;
    const result: TextStyle = { ...style, fonts: { ...style.fonts } };
    if (attr.sz !== undefined) result.size = clampAttr(number(attr.sz, 1800, part), 100, 400000);
    if (attr.baseline !== undefined) result.baseline = clampAttr(number(attr.baseline, 0, part), -100000, 100000);
    if (attr.spc !== undefined) result.characterSpacing = clampAttr(number(attr.spc, 0, part), -400000, 400000);
    if (attr.kern !== undefined) {
      const kerning = clampAttr(number(attr.kern, 0, part), 0, 400000);
      if (kerning === 1200) delete result.kerning;
      else result.kerning = kerning;
    }
    if (attr.lang && attr.lang.length >= 2 && attr.lang.length <= 35) result.lang = attr.lang;
    if (attr.b !== undefined) result.bold = bool(attr.b);
    if (attr.i !== undefined) result.italic = bool(attr.i);
    if (attr.u !== undefined) {
      const underline = UNDERLINE.value(attr.u);
      result.underline = underline ?? "single";
      if (!underline) styles.warn("unsupported-underline", "Simplified the underline style.");
    }
    if (attr.strike !== undefined) result.strike = isStruck(attr.strike);
    if (a(node, "solidFill")) result.color = styles.color(a(node, "solidFill"));
    for (const [tag, key] of [
      ["latin", "latin"],
      ["ea", "eastAsian"],
    ] as const) {
      const font = a(node, tag)?.attributes.typeface;
      if (font) result.fonts[key] = styles.font(font, key === "eastAsian", major);
    }
    const link = a(node, "hlinkClick");
    if (link) {
      const rel = styles.pkg.relationships(part).get(link.attributes[expandedName(NS.relationships, "id")] ?? "");
      const slideId = rel && !rel.external && rel.type === REL.slide ? styles.pkg.slideId(rel.target) : undefined;
      if (rel?.external && /^https?:|^mailto:/i.test(rel.target) && rel.target.length <= 2048) result.link = { url: rel.target };
      else if (slideId !== undefined && link.attributes.action === "ppaction://hlinksldjump") result.link = { slideId };
      else styles.warn("unsupported-link", "Omitted an unsupported link.");
    }
    if (attr.cap !== undefined) {
      if (attr.cap === "none" || attr.cap === "all" || attr.cap === "small") result.caps = attr.cap;
      else styles.warn("unsupported-text-style", "Omitted unknown capitalization.");
    }
    return result;
  };
  // Character properties that the model does not keep, resolved through the same inheritance as the style. Only the
  // runs that show text report them, so a master style that no text uses stays quiet.
  type RunDetails = { strike?: string; fill?: string; outline?: boolean; effects?: boolean; highlight?: boolean; symbol?: boolean };
  const runDetails = (details: RunDetails, node: XmlNode | undefined): RunDetails => {
    if (!node) return details;
    const result = { ...details };
    if (node.attributes.strike !== undefined) result.strike = node.attributes.strike;
    const fill = nodes(node).findLast((c) => ["solidFill", "gradFill", "pattFill", "blipFill", "noFill", "grpFill"].includes(c.name));
    if (fill) result.fill = fill.name;
    const outline = a(node, "ln");
    if (outline) result.outline = !a(outline, "noFill");
    const effects = a(node, "effectLst");
    if (effects) result.effects = nodes(effects).length > 0;
    if (a(node, "effectDag")) result.effects = true;
    if (a(node, "highlight")) result.highlight = true;
    if (a(node, "sym")?.attributes.typeface) result.symbol = true;
    return result;
  };
  const reportRun = (details: RunDetails) => {
    if (details.strike === "dblStrike") styles.warn("unsupported-strike", "Drew a double strikethrough as a single one.");
    if (details.fill && details.fill !== "solidFill")
      styles.warn("unsupported-text-fill", "Kept the inherited text color in place of a gradient, pattern, picture or empty fill.");
    if (details.outline) styles.warn("unsupported-text-outline", "Omitted a text outline.");
    if (details.effects) styles.warn("unsupported-text-effect", "Omitted text effects such as shadow, glow and reflection.");
    if (details.highlight) styles.warn("unsupported-highlight", "Omitted text highlighting.");
    if (details.symbol) styles.warn("unsupported-symbol-font", "Used the run's font for characters that name a symbol font.");
  };
  let inheritedSourceCount = 0;
  const paragraphSources = (level: number): XmlNode[] => {
    const out: XmlNode[] = [];
    const list = (node: XmlNode | undefined) => {
      for (const tag of ["defPPr", `lvl${level + 1}pPr`]) {
        const n = a(node, tag);
        if (n) out.push(n);
      }
    };
    // SmartArtの保存済み描画はスライドの入力枠ではなく、描画部品自身の書式を使う。
    if (!independentDrawing) {
      list(presentationStyle);
      list(masterStyle);
    }
    inheritedSourceCount = out.length;
    for (const n of bodies) {
      list(a(n, "lstStyle"));
      if (n !== body) {
        const para = nodes(n).find(
          (x) => x.namespace === NS.drawing && x.name === "p" && number(a(x, "pPr")?.attributes.lvl, 0, part) === level,
        );
        const prop = a(para, "pPr");
        if (prop) out.push(prop);
      }
    }
    return out;
  };
  const paragraphs: Paragraph[] = [];
  const sequences = new Map<number, { scheme: string; startAt: number }>();
  for (const para of nodes(body).filter((n) => n.namespace === NS.drawing && n.name === "p")) {
    const direct = a(para, "pPr");
    const level = clampAttr(number(direct?.attributes.lvl, 0, part), 0, 8);
    const sources = [...paragraphSources(level), ...(direct ? [direct] : [])];
    let style = base;
    let details: RunDetails = {};
    for (const [index, source] of sources.entries()) {
      if (tableText && index === inheritedSourceCount) style = { ...style, ...tableText, fonts: { ...style.fonts, ...tableText.fonts } };
      style = applyStyle(style, a(source, "defRPr"));
      details = runDetails(details, a(source, "defRPr"));
    }
    if (tableText && inheritedSourceCount === sources.length)
      style = { ...style, ...tableText, fonts: { ...style.fonts, ...tableText.fonts } };
    const props = createParagraph([], { level, endStyle: style });
    let bullet: Bullet = { kind: "none" };
    let bulletFont: string | undefined,
      bulletColor: TextStyle["color"] | undefined,
      bulletSize = 100000,
      bulletSizePoints: number | undefined;
    for (const source of sources) {
      const attrs = source.attributes;
      if (attrs.algn) {
        const align = PARAGRAPH_ALIGN.value(attrs.algn);
        props.align = align ?? "left";
        if (!align) styles.warn("unsupported-paragraph", "Approximated paragraph alignment as left aligned.");
      }
      props.marginLeft = clampAttr(number(attrs.marL, props.marginLeft, part), 0, MAX_LENGTH_EMU);
      props.indent = number(attrs.indent, props.indent, part);
      if (attrs.latinLnBrk !== undefined) props.latinLineBreak = bool(attrs.latinLnBrk);
      if (attrs.fontAlgn !== undefined) {
        const fontAlign = FONT_ALIGN.value(attrs.fontAlgn);
        if (fontAlign) props.fontAlign = fontAlign;
        else delete props.fontAlign;
      }
      if (attrs.defTabSz) props.defaultTabSize = clampAttr(number(attrs.defTabSz, 457200, part), 1, MAX_LENGTH_EMU);
      const tabs = a(source, "tabLst");
      if (tabs)
        props.tabs = nodes(tabs)
          .filter((t) => t.name === "tab")
          .slice(0, 32)
          .map((t) => ({
            position: clampAttr(number(t.attributes.pos, 0, part), 0, MAX_LENGTH_EMU),
            align: TAB_ALIGN.value(t.attributes.algn) ?? "left",
          }));
      for (const [tag, key] of [
        ["lnSpc", "lineSpacing"],
        ["spcBef", "spaceBefore"],
        ["spcAft", "spaceAfter"],
      ] as const) {
        const n = nodes(a(source, tag))[0];
        if (n) {
          const isPercent = n.name === "spcPct";
          props[key] = {
            kind: isPercent ? "percent" : "points",
            value: clampAttr(number(n.attributes.val, 0, part), 0, isPercent ? 13200000 : 158400),
          };
        }
      }
      const bf = a(source, "buFont");
      if (bf) bulletFont = bf.attributes.typeface;
      if (a(source, "buFontTx")) bulletFont = undefined;
      if (a(source, "buClr")) bulletColor = styles.color(a(source, "buClr"));
      if (a(source, "buClrTx")) bulletColor = undefined;
      if (a(source, "buSzPct")) {
        bulletSize = clampAttr(number(a(source, "buSzPct")?.attributes.val, 100000, part), 25000, 400000);
        bulletSizePoints = undefined;
      }
      if (a(source, "buSzTx")) {
        bulletSize = 100000;
        bulletSizePoints = undefined;
      }
      if (a(source, "buSzPts")) bulletSizePoints = clampAttr(number(a(source, "buSzPts")?.attributes.val, 100, part), 100, 400000);
      if (a(source, "buNone")) bullet = { kind: "none" };
      const char = a(source, "buChar")?.attributes.char;
      if (char) bullet = { kind: "char", char: [...char].slice(0, 2).join(""), size: bulletSize };
      const num = a(source, "buAutoNum");
      if (num) {
        const type = num.attributes.type ?? "arabicPeriod";
        const known = isOneOf(NUMBER_SCHEMES, type);
        if (!known) styles.warn("unsupported-bullet", "Approximated the numbering format with Arabic numerals.");
        const startAt = clampAttr(number(num.attributes.startAt, 1, part), 1, 32767);
        bullet = { kind: "number", scheme: known ? type : "arabicPeriod", startAt };
      }
      const picture = a(source, "buBlip");
      if (picture) {
        const assetId = styles.image(styles.sourcePart(source), a(picture, "blip")?.attributes[expandedName(NS.relationships, "embed")]);
        bullet = assetId ? { kind: "image", assetId, size: bulletSize } : { kind: "none" };
      }
      if (bool(attrs.rtl)) styles.warn("unsupported-paragraph", "Right-to-left paragraphs are not supported.");
    }
    if (bullet.kind !== "none") {
      if (bullet.kind !== "number" || bulletSize !== 100000) bullet.size = bulletSize;
      if (bulletSizePoints !== undefined) bullet.sizePoints = bulletSizePoints;
    }
    if (bullet.kind === "char" || bullet.kind === "number") {
      if (bulletFont) bullet.font = styles.font(bulletFont, false);
      if (bulletColor) bullet.color = bulletColor;
    }
    for (const deeper of sequences.keys()) if (deeper > level) sequences.delete(deeper);
    if (bullet.kind === "number") {
      // PowerPoint continues a sequence only while the scheme and startAt stay the same. An explicit start at its head is kept as such.
      const { scheme, startAt } = bullet;
      const previous = sequences.get(level);
      const open = previous?.scheme === scheme ? previous : undefined;
      if (open ? open.startAt !== startAt : a(direct, "buAutoNum")?.attributes.startAt !== undefined) bullet.restart = true;
      sequences.set(level, { scheme, startAt });
    } else sequences.delete(level);
    props.bullet = bullet;
    const inlines: Inline[] = [];
    for (const run of nodes(para)) {
      if (run.namespace !== NS.drawing) {
        styles.warn("unsupported-text-element", "Omitted an unknown text extension.");
        continue;
      }
      if (run.name === "pPr" || run.name === "endParaRPr") continue;
      if (!["r", "br", "fld"].includes(run.name)) {
        styles.warn("unsupported-text-element", "Omitted an unsupported text element.");
        continue;
      }
      const runStyle = applyStyle(style, a(run, "rPr"));
      if (run.name === "br") inlines.push({ type: "break", style: runStyle });
      else {
        // ページ番号のフィールドは、保存値ではなくスライドの実際の位置を表示する（保存値は並べ替えで古くなる）。
        const slideNumber =
          run.name === "fld" && run.attributes.type === "slidenum" && keptField !== "slideNumber" ? styles.slideNumber : undefined;
        const text = slideNumber !== undefined ? String(slideNumber) : textOf(a(run, "t"));
        for (const [i, segment] of text.split(/\r\n|\r|\n/).entries()) {
          if (i) inlines.push({ type: "break", style: runStyle });
          if (segment) inlines.push({ type: "text", text: segment, style: runStyle });
        }
        if (text.trim()) reportRun(runDetails(details, a(run, "rPr")));
        if (slideNumber !== undefined)
          styles.warn("unsupported-field", "Converted a page number mixed with text to the text of the current number.");
        else if (run.name === "fld" && !(keptField === "slideNumber" && run.attributes.type === "slidenum") && keptField !== "date")
          styles.warn("unsupported-field", "Converted a field to its saved display text.");
      }
    }
    props.inlines = inlines;
    const end = a(para, "endParaRPr");
    // 省略時にマスターの大きな文字サイズへ戻すと、見えない段落末が行高を広げる。
    // 明示された段落末書式は従来どおり解決し、省略時だけ末尾のラン（なければ段落の既定）を使う。
    props.endStyle = end ? applyStyle(style, end) : (inlines.at(-1)?.style ?? style);
    paragraphs.push(props);
  }
  const result = createTextBody(paragraphs);
  for (const [key, attr] of [
    ["left", "lIns"],
    ["top", "tIns"],
    ["right", "rIns"],
    ["bottom", "bIns"],
  ] as const)
    result.insets[key] = clampAttr(number(bodyAttrs[attr], result.insets[key], part), 0, MAX_LENGTH_EMU);
  result.anchor = TEXT_ANCHOR.value(bodyAttrs.anchor) ?? "top";
  result.wrap = bodyAttrs.wrap !== "none";
  const vertical = readTextVertical(bodyAttrs.vert, styles);
  if (vertical !== undefined) result.vertical = vertical;
  if (bodyAttrs.spcFirstLastPara !== undefined) result.paragraphSpacingAtEdges = bool(bodyAttrs.spcFirstLastPara);
  const autofit = bodies
    .flatMap((n) =>
      nodes(a(n, "bodyPr")).filter((c) => c.namespace === NS.drawing && ["noAutofit", "normAutofit", "spAutoFit"].includes(c.name)),
    )
    .at(-1);
  if (autofit?.name === "normAutofit") {
    const scale = clampAttr(Math.round(percentage(autofit.attributes.fontScale, part) * 100000), 1, 100000);
    const reduction = clampAttr(Math.round(percentage(autofit.attributes.lnSpcReduction ?? "0", part) * 100000), 0, 2147483647);
    result.autofit = {
      kind: "shrinkText",
      fontScale: scale,
      ...(autofit.attributes.lnSpcReduction !== undefined ? { lineSpacingReduction: reduction } : {}),
    };
  }
  if (autofit?.name === "spAutoFit") result.autofit = { kind: "resizeShape" };
  if (number(bodyAttrs.numCol, 1, part) !== 1 || number(bodyAttrs.rot, 0, part) !== 0)
    styles.warn("unsupported-text-layout", "Multiple text columns and rotation of individual characters are not supported.");
  return result;
}

export function readTextVertical(value: string | undefined, styles: Styles): TextBody["vertical"] {
  if (value === undefined) return;
  if (isOneOf(TEXT_DIRECTIONS, value)) return value;
  styles.warn("unsupported-text-layout", "Imported an unknown text direction as horizontal.");
  return "horz";
}

/** 整数だけの番号枠として復元できる本文に限定する。混在フィールドは診断付きで文字にする。 */
export function isSlideNumberBody(body: XmlNode | undefined): boolean {
  const paragraphs = nodes(body).filter((n) => n.namespace === NS.drawing && n.name === "p");
  const runs = paragraphs.flatMap((n) => nodes(n).filter((r) => r.namespace === NS.drawing && !["pPr", "endParaRPr"].includes(r.name)));
  return paragraphs.length === 1 && runs.length === 1 && runs[0]!.name === "fld" && runs[0]!.attributes.type === "slidenum";
}

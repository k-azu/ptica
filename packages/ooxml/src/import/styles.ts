import {
  type Color,
  createEmptyDeck,
  type Fill,
  type FontRef,
  type Line,
  PATTERN_PRESETS,
  type Theme,
  type ThemeColorName,
} from "@ptica/core/app-api";
import { normalizeAngle } from "@ptica/core/engine";
import * as schema from "@ptica/core/schema";
import { isPresetGeometry, presetDefinition } from "@ptica/drawingml/geometry";
import { GradientFill } from "@ptica/drawingml/paint";
import { COLOR_MAP, isOneOf, literals, oneOf, typefaceTheme } from "../enums.ts";
import { hslColor, presetColor, scrgbColor, systemColor, transformColor } from "./colors.ts";
import type { Warn } from "./diagnostics.ts";
import { a, bool, codePoints, nodes, number, p, percentage, placeholder, shapeTree } from "./helpers.ts";
import type { PptxPackage } from "./index.ts";
import { DEFAULT_IMPORT_LABELS } from "./labels.ts";
import { expandedName, NS, requiredAttribute, type XmlNode } from "./xml.ts";

export function related(pkg: PptxPackage, part: string, kind: string): string | undefined {
  return [...pkg.relationships(part).values()].find((r) => !r.external && r.type === `${NS.relationships}/${kind}`)?.target;
}

const sourceParts = new WeakMap<XmlNode, string>();

/**
 * マスターで継承する入力枠の種類。マスターが持つのは title・body・dt・ftr・sldNum だけで、
 * ctrTitle は title、subTitle・obj と内容の入力枠（pic・tbl・chart など）は body から継承する。
 * subTitle が body を継承しないと、副題の文字がマスターの本文の書式を失う。
 */
export function masterPlaceholderType(type: string | undefined): "title" | "body" | "dt" | "ftr" | "sldNum" {
  if (type === "title" || type === "ctrTitle") return "title";
  if (type === "dt" || type === "ftr" || type === "sldNum") return type;
  return "body";
}

/** Slides name theme colors through the color map. A master without one uses PowerPoint's. */
const DEFAULT_COLOR_MAP: Readonly<Record<string, string>> = Object.fromEntries(COLOR_MAP.entries().map(([theme, name]) => [name, theme]));
const PATTERNS = new Set(PATTERN_PRESETS);
const TILE = schema.Fill.anyOf[4].properties.tile;
const TILE_ALIGNMENTS = literals(TILE.properties.alignment);
const TILE_FLIPS = literals(TILE.properties.flip);
const GRADIENT_PATHS = literals(GradientFill.properties.path.properties.kind);
const GRADIENT_FLIPS = literals(GradientFill.properties.flip);
const DASHES = literals(schema.Line.anyOf[1].properties.dash);
const END_TYPES = literals(schema.LineEnd.properties.type);
const END_WIDTHS = literals(schema.LineEnd.properties.width);
const END_LENGTHS = literals(schema.LineEnd.properties.length);
const clamp = (value: number, min: number, max: number) => Math.max(min, Math.min(max, value));

/** スライドに1つしか置かない種類。idx が一致しないときは、この種類に限ってレイアウトを種類で探す。 */
const SINGLE_PLACEHOLDERS = new Set(["title", "ctrTitle", "subTitle", "dt", "ftr", "sldNum"]);

/** Outline properties that a shape inherits but the model does not keep, resolved to the values that apply. */
export type OutlineDetails = { compound?: string; customDash?: boolean; cap?: string; join?: string };

/** Whether a stroked path of the geometry (a:prstGeom or a:custGeom) has ends, where the line cap shows. */
export function strokesOpenPath(geometry: XmlNode | undefined): boolean {
  const open = (commands: string[]) =>
    commands.at(-1) !== "close" || commands.some((command, i) => command === "moveTo" && i > 0 && commands[i - 1] !== "close");
  if (geometry?.name === "prstGeom") {
    const name = geometry.attributes.prst ?? "";
    return (
      isPresetGeometry(name) &&
      presetDefinition(name).paths.some((path) => path.stroke !== "false" && open(path.commands.map((c) => c[0]!)))
    );
  }
  return nodes(a(geometry, "pathLst")).some(
    (path) => !["0", "false"].includes(path.attributes.stroke ?? "") && open(nodes(path).map((c) => c.name)),
  );
}

/** What one slide, master or layout reads with, besides its part. */
interface StylesOptions {
  layoutPart?: string | undefined;
  masterPart?: string | undefined;
  /** Names a theme without a name. */
  themeName?: string;
  /** The number that the slide shows, counted from the starting number. Masters and layouts have none. */
  slideNumber?: number;
  /** Returns the asset ID of the image that rid of part names, or undefined after reporting why with warn. */
  resolveImage?: (part: string, rid: string | undefined, warn: Warn) => string | undefined;
}

export class Styles {
  /** The number that slide-number fields in the text of the slide show. Masters and layouts have none. */
  readonly slideNumber: number | undefined;
  private readonly resolveImage: NonNullable<StylesOptions["resolveImage"]>;
  sourcePart(node: XmlNode): string {
    return sourceParts.get(node) ?? this.part;
  }
  readonly theme: Theme;
  readonly colorMap: Record<string, string>;
  readonly layout: XmlNode | undefined;
  readonly master: XmlNode | undefined;
  readonly layoutPart: string | undefined;
  readonly masterPart: string | undefined;
  readonly themeRoot: XmlNode | undefined;
  private readonly layoutByIndex = new Map<number, XmlNode>();
  private readonly layoutByType = new Map<string, XmlNode>();
  private readonly masterByType = new Map<string, XmlNode>();
  readonly pkg: PptxPackage;
  readonly part: string;
  readonly warn: Warn;
  constructor(pkg: PptxPackage, part: string, slide: XmlNode, warn: Warn, options: StylesOptions = {}) {
    this.pkg = pkg;
    this.part = part;
    this.warn = warn;
    this.slideNumber = options.slideNumber;
    this.resolveImage = options.resolveImage ?? (() => undefined);
    this.layoutPart = options.layoutPart ?? related(pkg, part, "slideLayout");
    this.layout = this.layoutPart ? pkg.xml(this.layoutPart) : undefined;
    this.masterPart = options.masterPart ?? (this.layoutPart ? related(pkg, this.layoutPart, "slideMaster") : undefined);
    this.master = this.masterPart ? pkg.xml(this.masterPart) : undefined;
    const themePart = (this.masterPart && related(pkg, this.masterPart, "theme")) || related(pkg, pkg.presentationPart, "theme");
    this.themeRoot = themePart ? pkg.xml(themePart) : undefined;
    for (const source of [pkg.presentationPart, this.masterPart, this.layoutPart, part])
      if (source) this.registerSource(pkg.xml(source), source);
    this.theme = createEmptyDeck().theme;
    this.colorMap = { ...DEFAULT_COLOR_MAP, ...p(this.master, "clrMap")?.attributes };
    const masterMap = { ...this.colorMap };
    for (const root of [this.layout, slide]) {
      if (a(p(root, "clrMapOvr"), "masterClrMapping")) Object.assign(this.colorMap, masterMap);
      const over = a(p(root, "clrMapOvr"), "overrideClrMapping");
      if (over) Object.assign(this.colorMap, over.attributes);
    }
    const te = a(this.themeRoot, "themeElements");
    for (const n of nodes(a(te, "clrScheme"))) {
      if (!Object.hasOwn(this.theme.colors, n.name)) continue;
      const c = nodes(n)[0];
      const rgb = c?.name === "sysClr" ? (c.attributes.lastClr ?? systemColor(c.attributes.val)) : c?.attributes.val;
      if (rgb && /^[0-9a-f]{6}$/i.test(rgb)) this.theme.colors[n.name as ThemeColorName] = rgb.toUpperCase();
    }
    this.theme.name = this.themeRoot?.attributes.name ?? options.themeName ?? DEFAULT_IMPORT_LABELS.themeName;
    for (const [key, tag] of [
      ["major", "majorFont"],
      ["minor", "minorFont"],
    ] as const) {
      const font = a(a(te, "fontScheme"), tag);
      this.theme.fonts[key].latin = a(font, "latin")?.attributes.typeface || this.theme.fonts[key].latin;
      this.theme.fonts[key].eastAsian =
        a(font, "ea")?.attributes.typeface ||
        nodes(font).find((n) => n.name === "font" && n.attributes.script === "Jpan")?.attributes.typeface ||
        this.theme.fonts[key].eastAsian;
    }
    for (const n of nodes(shapeTree(this.layout))) {
      const ph = placeholder(n);
      if (!ph) continue;
      this.layoutByIndex.set(number(ph.attributes.idx, 0, this.layoutPart!), n);
      const type = ph.attributes.type ?? "obj";
      if (!this.layoutByType.has(type)) this.layoutByType.set(type, n);
    }
    for (const n of nodes(shapeTree(this.master))) {
      const ph = placeholder(n);
      if (ph) this.masterByType.set(ph.attributes.type ?? "obj", n);
    }
    for (const source of [part, this.layoutPart])
      if (source && related(pkg, source, "themeOverride")) this.warn("unsupported-theme-override", "Theme overrides are not supported.");
  }
  registerSource(node: XmlNode, part: string): void {
    if (sourceParts.has(node)) return;
    sourceParts.set(node, part);
    for (const c of nodes(node)) this.registerSource(c, part);
  }
  /** Returns a copy for the content of part, such as one element of it, that names part in errors and reports with warn. */
  reportingTo(part: string, warn: Warn): Styles {
    return Object.assign(Object.create(Styles.prototype) as Styles, this, { part, warn });
  }
  /**
   * Returns a copy for the master and layout that a slide reads with its styles. Their text does not show the number of
   * the first slide that uses them.
   */
  withoutSlideNumber(): Styles {
    return Object.assign(Object.create(Styles.prototype) as Styles, this, { slideNumber: undefined });
  }
  image(part: string, rid: string | undefined): string | undefined {
    return this.resolveImage(part, rid, this.warn);
  }
  chain(node: XmlNode): XmlNode[] {
    const ph = placeholder(node);
    if (!ph) return [node];
    const own = ph.attributes.type;
    // idx が優先。一致しなければ、1枚に1つの種類だけ種類で探す（title と ctrTitle は同じ枠）。
    const layout =
      this.layoutByIndex.get(number(ph.attributes.idx, 0, this.part)) ??
      (own && SINGLE_PLACEHOLDERS.has(own)
        ? (this.layoutByType.get(own) ??
          (own === "ctrTitle" ? this.layoutByType.get("title") : own === "title" ? this.layoutByType.get("ctrTitle") : undefined))
        : undefined);
    const type = masterPlaceholderType((layout && placeholder(layout)?.attributes.type) ?? own ?? "obj");
    const master =
      nodes(shapeTree(this.master)).find(
        (n) => placeholder(n)?.attributes.idx === ph.attributes.idx && masterPlaceholderType(placeholder(n)?.attributes.type) === type,
      ) ?? this.masterByType.get(type);
    return [...new Set([master, layout, node].filter((n): n is XmlNode => !!n))];
  }
  font(value: string | undefined, _eastAsian: boolean, major = false): FontRef {
    const theme = typefaceTheme(value) ?? (major ? "major" : "minor");
    return value && !value.startsWith("+") ? { kind: "name", value: codePoints(value, 128) } : { kind: "theme", value: theme };
  }
  color(parent: XmlNode | undefined, fallback = "000000", ph?: Color): Color {
    const c = nodes(parent).find(
      (n) => n.namespace === NS.drawing && ["srgbClr", "sysClr", "schemeClr", "prstClr", "scrgbClr", "hslClr"].includes(n.name),
    );
    if (!c) return { kind: "rgb", value: fallback };
    let value = c.attributes.val ?? "";
    let alpha = 100000;
    let base: Color | undefined;
    if (c.name === "schemeClr") {
      if (value === "phClr" && ph) {
        base = ph;
        value = ph.kind === "rgb" ? ph.value : this.theme.colors[ph.value];
        alpha = ph.alpha ?? 100000;
      } else {
        const name = (this.colorMap[value] ?? value) as ThemeColorName;
        if (Object.hasOwn(this.theme.colors, name)) base = { kind: "theme", value: name };
        value = this.theme.colors[name] ?? fallback;
      }
    } else if (c.name === "sysClr") value = c.attributes.lastClr ?? systemColor(c.attributes.val) ?? fallback;
    else if (c.name === "prstClr") {
      const preset = presetColor(c.attributes.val);
      if (!preset) this.warn("unsupported-color", "Approximated an unknown named color with the default color.");
      value = preset ?? fallback;
    } else if (c.name === "hslClr") value = hslColor(c, this.part);
    else if (c.name === "scrgbClr") value = scrgbColor(c, this.part);
    else if (c.name !== "srgbClr") {
      this.warn("unsupported-color", "Approximated an unsupported color with the default color.");
      value = fallback;
    }
    if (!/^[0-9a-f]{6}$/i.test(value)) {
      this.warn("invalid-color", "Used the default color because a color is invalid.");
      value = fallback;
    }
    return transformColor(
      value,
      alpha,
      c,
      this.part,
      () => this.warn("unsupported-color-transform", "Omitted unsupported color transforms."),
      base,
    );
  }
  /** The opacity that a blip gives its picture. */
  opacity(blip: XmlNode | undefined): number | undefined {
    const effect = a(blip, "alphaModFix");
    return effect && clamp(Math.round(percentage(effect.attributes.amt ?? "100000", this.part) * 100000), 0, 100000);
  }
  /** part は画像の参照を解決する部品。テーマの塗りのように解決できないときは省く。 */
  fill(node: XmlNode | undefined, fallback: Fill = { kind: "none" }, ph?: Color, groupFill?: Fill, part?: string): Fill {
    const fill = nodes(node).find(
      (n) => n.namespace === NS.drawing && ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"].includes(n.name),
    );
    if (!fill) return fallback;
    if (fill.name === "noFill") return { kind: "none" };
    if (fill.name === "solidFill") return { kind: "solid", color: this.color(fill, "000000", ph) };
    if (fill.name === "grpFill" && groupFill) return groupFill;
    if (fill.name === "blipFill" && part) {
      const blip = a(fill, "blip");
      const assetId = this.image(part, blip?.attributes[expandedName(NS.relationships, "embed")]);
      if (assetId) {
        const tile = a(fill, "tile");
        const alpha = this.opacity(blip);
        if (nodes(blip).some((n) => !["extLst", "alphaModFix"].includes(n.name)))
          this.warn("unsupported-image-effect", "Omitted unsupported image effects.");
        const rect = a(fill, "srcRect")?.attributes;
        const side = (key: string) => number(rect?.[key], 0, this.part);
        const crop = { left: side("l"), top: side("t"), right: side("r"), bottom: side("b") };
        const usable = crop.left + crop.right < 100000 && crop.top + crop.bottom < 100000;
        const image: Extract<Fill, { kind: "image" }> = {
          kind: "image",
          assetId,
          crop: usable ? crop : { left: 0, top: 0, right: 0, bottom: 0 },
        };
        if (alpha !== undefined) image.alpha = alpha;
        if (tile) {
          const rawAlgn = tile.attributes.algn ?? "tl";
          const rawFlip = tile.attributes.flip ?? "none";
          const alignment = oneOf(TILE_ALIGNMENTS, rawAlgn, "tl");
          const flip = oneOf(TILE_FLIPS, rawFlip, "none");
          if (alignment !== rawAlgn || flip !== rawFlip)
            this.warn("unsupported-image-effect", "Replaced unknown image tile alignment or flip with defaults.");
          image.tile = {
            x: number(tile.attributes.tx, 0, part),
            y: number(tile.attributes.ty, 0, part),
            scaleX: clamp(Math.round(percentage(tile.attributes.sx ?? "100000", part) * 100000), 1, 2147483647),
            scaleY: clamp(Math.round(percentage(tile.attributes.sy ?? "100000", part) * 100000), 1, 2147483647),
            alignment,
            flip,
          };
        }
        return image;
      }
    }
    if (fill.name === "pattFill") {
      const preset = fill.attributes.prst ?? "pct5";
      if (!isOneOf(PATTERNS, preset)) {
        this.warn("unsupported-fill", "Filled an unknown pattern with its foreground color.");
        return { kind: "solid", color: this.color(a(fill, "fgClr"), "000000", ph) };
      }
      // 色の省略時は前景が黒、背景が白（ECMA-376 20.1.8.47）。
      return {
        kind: "pattern",
        preset,
        foreground: this.color(a(fill, "fgClr"), "000000", ph),
        background: this.color(a(fill, "bgClr"), "FFFFFF", ph),
      };
    }
    if (fill.name === "gradFill") {
      const inherited = fallback.kind === "gradient" ? fallback : undefined;
      const list = a(fill, "gsLst");
      const stops = list
        ? nodes(list)
            .filter((n) => n.namespace === NS.drawing && n.name === "gs")
            .map((stop) => {
              const rawPos = Math.round(percentage(requiredAttribute(stop, "pos", this.part), this.part) * 100000);
              const position = clamp(rawPos, 0, 100000);
              if (position !== rawPos) this.warn("invalid-gradient", "Clamped an out-of-range gradient stop position.");
              return {
                position,
                color: this.color(stop, "000000", ph),
              };
            })
        : (inherited?.stops ?? [
            { position: 0, color: { kind: "rgb" as const, value: "000000" } },
            { position: 100000, color: { kind: "rgb" as const, value: "FFFFFF" } },
          ]);
      if (stops.length >= 2 && stops.length <= 256) {
        const tile = a(fill, "tileRect");
        const relativeRect = (attributes: Record<string, string>) => {
          const side = (key: string) => Math.round(percentage(attributes[key] ?? "0", this.part) * 100000);
          return { left: side("l"), top: side("t"), right: side("r"), bottom: side("b") };
        };
        const tileRect = tile ? relativeRect(tile.attributes) : inherited?.tileRect;
        const rotWithShape = bool(fill.attributes.rotWithShape, inherited?.rotWithShape ?? true);
        const rawFlip = fill.attributes.flip ?? inherited?.flip ?? "none";
        const flip = oneOf(GRADIENT_FLIPS, rawFlip, "none");
        if (!rotWithShape)
          this.warn("unsupported-gradient", "Kept the fixed gradient direction, but drawing approximates it as rotating with the shape.");
        if (tileRect && (tileRect.left + tileRect.right >= 100000 || tileRect.top + tileRect.bottom >= 100000))
          this.warn(
            "unsupported-gradient",
            "Kept a gradient reference rectangle with a size of zero or less, but drawing approximates it as the whole shape.",
          );
        if (flip !== rawFlip) this.warn("unsupported-gradient", "Approximated an unknown gradient flip as no flip.");
        const lin = a(fill, "lin");
        const pathNode = a(fill, "path");
        // lin・path のどちらもないときは参照元の形を引き継ぐ。
        let path = lin ? undefined : inherited?.path;
        if (pathNode) {
          const kind = pathNode.attributes.path ?? "circle";
          const rect = a(pathNode, "fillToRect")?.attributes ?? {};
          path = { kind: oneOf(GRADIENT_PATHS, kind, "circle"), focus: relativeRect(rect) };
          if (path.kind !== kind) this.warn("unsupported-gradient", "Approximated an unknown gradient type as circular.");
        }
        return {
          kind: "gradient",
          angle: normalizeAngle(number(lin?.attributes.ang, inherited?.angle ?? 0, this.part)),
          scaled: bool(lin?.attributes.scaled, inherited?.scaled ?? false),
          stops: stops.toSorted((a, b) => a.position - b.position),
          ...(tileRect && Object.values(tileRect).some((v) => v !== 0) ? { tileRect } : {}),
          ...(flip !== "none" ? { flip } : {}),
          ...(!rotWithShape ? { rotWithShape: false } : {}),
          ...(path ? { path } : {}),
        };
      }
    }
    this.warn("unsupported-fill", "Simplified an unsupported fill.");
    const stop = nodes(a(fill, "gsLst"))[0];
    return stop ? { kind: "solid", color: this.color(stop, "FFFFFF", ph) } : fallback;
  }
  line(node: XmlNode | undefined, fallback: Line = { kind: "none" }, ph?: Color): Line {
    if (!node) return fallback;
    if (a(node, "noFill")) return { kind: "none" };
    const fill = this.fill(
      node,
      fallback.kind === "solid" ? { kind: "solid", color: fallback.color } : { kind: "solid", color: { kind: "rgb", value: "000000" } },
      ph,
    );
    if (fill.kind === "none") return { kind: "none" };
    if (fill.kind === "gradient") this.warn("unsupported-line-fill", "Approximated a line gradient with its first color.");
    if (fill.kind === "pattern") this.warn("unsupported-line-fill", "Approximated a line pattern with its foreground color.");
    if (fill.kind === "image") return fallback;
    const dash = a(node, "prstDash")?.attributes.val ?? (fallback.kind === "solid" ? fallback.dash : "solid");
    const end = (tag: "headEnd" | "tailEnd"): Extract<Line, { kind: "solid" }>["headEnd"] => {
      const attr = a(node, tag)?.attributes;
      const type = attr?.type ?? (fallback.kind === "solid" ? fallback[tag].type : "none");
      const width = attr?.w ?? (fallback.kind === "solid" ? fallback[tag].width : "med");
      const length = attr?.len ?? (fallback.kind === "solid" ? fallback[tag].length : "med");
      return { type: oneOf(END_TYPES, type, "none"), width: oneOf(END_WIDTHS, width, "med"), length: oneOf(END_LENGTHS, length, "med") };
    };
    if (!isOneOf(DASHES, dash)) this.warn("unsupported-line", "Replaced an unsupported dash style with a solid line.");
    const rawWidth = number(node.attributes.w, fallback.kind === "solid" ? fallback.width : 9525, this.part);
    const width = clamp(rawWidth, 0, 20116800);
    if (width !== rawWidth) this.warn("invalid-line", "Clamped an out-of-range line width.");
    return {
      kind: "solid",
      color: fill.kind === "gradient" ? fill.stops[0]!.color : fill.kind === "pattern" ? fill.foreground : fill.color,
      width,
      dash: oneOf(DASHES, dash, "solid"),
      headEnd: end("headEnd"),
      tailEnd: end("tailEnd"),
    };
  }
  /** Merges, in inheritance order, the outline properties that the model does not keep. */
  outlineDetails(node: XmlNode | undefined, details: OutlineDetails): OutlineDetails {
    if (!node) return details;
    const result = { ...details };
    if (node.attributes.cmpd !== undefined) result.compound = node.attributes.cmpd;
    if (node.attributes.cap !== undefined) result.cap = node.attributes.cap;
    if (a(node, "custDash")) result.customDash = true;
    else if (a(node, "prstDash")) result.customDash = false;
    const join = ["round", "bevel", "miter"].find((tag) => a(node, tag));
    if (join) result.join = join;
    return result;
  }
  /**
   * Reports what a shape outline loses. Ptica draws flat ends and mitered joins, as PowerPoint does when no outline names
   * them. A cap shows only where the stroke has ends, and below 3 pt a join differs by well under a point, so neither is
   * reported where it cannot be seen. Table borders report their own simplification.
   */
  reportOutline(details: OutlineDetails, line: Extract<Line, { kind: "solid" }>, ends: boolean): void {
    if (details.compound !== undefined && details.compound !== "sng")
      this.warn("unsupported-line-compound", "Drew a double or triple line as a single line.");
    if (details.customDash) this.warn("unsupported-line-dash", "Replaced a custom dash pattern with a solid line.");
    if ((details.cap === "rnd" || details.cap === "sq") && (ends || line.dash !== "solid"))
      this.warn("unsupported-line-cap", "Drew round or square line ends as flat ends.");
    if ((details.join === "round" || details.join === "bevel") && line.width >= 38100)
      this.warn("unsupported-line-join", "Drew round or bevel line joins as mitered joins.");
  }
  matrix(ref: XmlNode | undefined, line = false): { node: XmlNode | undefined; color: Color } {
    const index = number(ref?.attributes.idx, 0, this.part);
    const fmt = a(a(this.themeRoot, "themeElements"), "fmtScheme");
    const list = a(fmt, line ? "lnStyleLst" : index >= 1001 ? "bgFillStyleLst" : "fillStyleLst");
    return { node: nodes(list)[index - (!line && index >= 1001 ? 1001 : 1)], color: this.color(ref) };
  }
  background(slide: XmlNode, roots = [this.master, this.layout, slide]): Fill {
    let result: Fill = { kind: "solid", color: { kind: "rgb", value: "FFFFFF" } };
    for (const root of roots) {
      const bg = p(p(root, "cSld"), "bg");
      if (p(bg, "bgPr")) result = this.fill(p(bg, "bgPr"), result, undefined, undefined, root && this.sourcePart(root));
      const ref = p(bg, "bgRef");
      if (ref) {
        const item = this.matrix(ref);
        if (item.node) result = this.fill({ ...item.node, children: [item.node] }, result, item.color);
      }
    }
    return result;
  }
}

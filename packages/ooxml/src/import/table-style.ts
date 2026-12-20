import type { Fill, Line, TextStyle } from "@ptica/core/engine";
import { builtinTableStyleXml } from "./builtin-table-styles.ts";
import { PptxImportError } from "./diagnostics.ts";
import { a, bool, nodes, number, textOf } from "./helpers.ts";
import type { PptxPackage } from "./index.ts";
import { related, type Styles } from "./styles.ts";
import { NS, type XmlNode } from "./xml.ts";

export type TableTextDefaults = Partial<Pick<TextStyle, "bold" | "italic" | "color">> & { fonts?: Partial<TextStyle["fonts"]> };
type Side = "left" | "right" | "top" | "bottom";
type BorderName = Side | "insideH" | "insideV";
interface Region {
  fill?: Fill;
  text: TableTextDefaults;
  borders: Partial<Record<BorderName, Line>>;
}
const indexes = new WeakMap<PptxPackage, Map<string, XmlNode>>();

function definition(properties: XmlNode | undefined, styles: Styles): XmlNode | undefined {
  const inline = a(properties, "tableStyle");
  if (inline) return inline;
  const id = textOf(a(properties, "tableStyleId")).trim().toUpperCase();
  if (!id) return undefined;
  let index = indexes.get(styles.pkg);
  if (!index) {
    index = new Map();
    const part = related(styles.pkg, styles.pkg.presentationPart, "tableStyles");
    if (part)
      for (const node of nodes(styles.pkg.xml(part))) {
        if (node.namespace !== NS.drawing || node.name !== "tblStyle") continue;
        const key = node.attributes.styleId?.toUpperCase();
        if (!key || index.has(key)) throw new PptxImportError("invalid-table-style", "A table style ID is missing or duplicated.", part);
        index.set(key, node);
      }
    indexes.set(styles.pkg, index);
  }
  let found = index.get(id);
  if (!found) {
    // PowerPoint以外のアプリは、組み込みのスタイルを定義なしにIDだけで参照することがある。
    const builtin = builtinTableStyleXml(id);
    if (builtin) {
      found = styles.pkg.parseXml(builtin, styles.part);
      index.set(id, found);
    } else
      styles.warn("unsupported-table-style", "Used direct cell formatting and defaults because the table style definition is missing.");
  }
  return found;
}

export function tableStyle(properties: XmlNode | undefined, styles: Styles, rows: number, columns: number) {
  const root = definition(properties, styles);
  if (!root) return undefined;
  const first = bool(properties?.attributes.firstRow),
    last = bool(properties?.attributes.lastRow),
    band = bool(properties?.attributes.bandRow);
  if (["firstCol", "lastCol", "bandCol"].some((key) => bool(properties?.attributes[key])))
    styles.warn("unsupported-table-style-region", "Conditional table styles for columns and corner cells are not supported.");
  if (a(root, "tblBg")) styles.warn("unsupported-table-style-background", "Table style backgrounds are not supported.");
  if (rows === 1 && first && last)
    styles.warn("unsupported-table-style-row", "In a single-row table, header row formatting takes precedence over the last row.");
  const regions = new Map<string, Region>();
  const reference = (node: XmlNode, line = false) => {
    const item = styles.matrix(node, line);
    if (!item.node && number(node.attributes.idx, 0, styles.part) !== 0)
      styles.warn("missing-table-style-reference", "Cannot resolve a theme reference in the table style.");
    return item;
  };
  const read = (name: string): Region => {
    const cached = regions.get(name);
    if (cached) return cached;
    const node = a(root, name),
      cell = a(node, "tcStyle"),
      tx = a(node, "tcTxStyle");
    const result: Region = { text: {}, borders: {} };
    const fill = a(cell, "fill");
    if (fill) result.fill = styles.fill(fill);
    else if (a(cell, "fillRef")) {
      const item = reference(a(cell, "fillRef")!);
      result.fill = item.node ? styles.fill({ ...item.node, children: [item.node] }, undefined, item.color) : { kind: "none" };
    }
    if (a(cell, "cell3D")) styles.warn("unsupported-table-style-effect", "3-D effects in table styles are not supported.");
    const borders = a(cell, "tcBdr");
    for (const side of ["left", "right", "top", "bottom", "insideH", "insideV"] as const) {
      const border = a(borders, side),
        line = a(border, "ln");
      if (line) {
        result.borders[side] = styles.line(line);
        if ((line.attributes.cmpd && line.attributes.cmpd !== "sng") || a(line, "custDash"))
          styles.warn("unsupported-table-border", "Simplified unsupported borders in the table style.");
      } else if (a(border, "lnRef")) {
        const item = reference(a(border, "lnRef")!, true);
        result.borders[side] = item.node ? styles.line(item.node, undefined, item.color) : { kind: "none" };
      }
    }
    if (a(borders, "tl2br") || a(borders, "tr2bl"))
      styles.warn("unsupported-table-border", "Diagonal borders in table styles are not supported.");
    for (const [attr, key] of [
      ["b", "bold"],
      ["i", "italic"],
    ] as const) {
      const value = tx?.attributes[attr];
      if (value === "on" || value === "off") result.text[key] = value === "on";
      else if (value !== undefined && value !== "def") styles.warn("unsupported-table-text-style", "Invalid text decoration in the table.");
    }
    if (
      nodes(tx).some(
        (n) => n.namespace === NS.drawing && ["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"].includes(n.name),
      )
    )
      result.text.color = styles.color(tx);
    if (a(tx, "schemeClr")?.attributes.val === "phClr")
      styles.warn("unsupported-table-text-style", "Placeholder text colors in table styles are not supported.");
    const ref = a(tx, "fontRef"),
      font = a(tx, "font");
    if (ref) {
      if (ref.attributes.idx === "major" || ref.attributes.idx === "minor")
        result.text.fonts = {
          latin: styles.font(undefined, false, ref.attributes.idx === "major"),
          eastAsian: styles.font(undefined, true, ref.attributes.idx === "major"),
        };
      else if (ref.attributes.idx !== "none") styles.warn("unsupported-table-text-style", "Cannot resolve a font reference in the table.");
    }
    if (font) {
      for (const [tag, key] of [
        ["latin", "latin"],
        ["ea", "eastAsian"],
      ] as const) {
        const value = a(font, tag)?.attributes.typeface;
        if (value) {
          result.text.fonts ??= {};
          result.text.fonts[key] = styles.font(value, key === "eastAsian");
        }
      }
    }
    regions.set(name, result);
    return result;
  };
  const rowStyles = new Map<number, { layers: Region[]; text: TableTextDefaults; fill?: Fill }>();
  return (row: number, column: number, rowSpan: number, columnSpan: number) => {
    let cached = rowStyles.get(row);
    if (!cached) {
      const layers = [read("wholeTbl")];
      if (band && !(first && row === 0) && !(last && row === rows - 1))
        layers.push(read((row - (first ? 1 : 0)) % 2 === 0 ? "band1H" : "band2H"));
      if (last && row === rows - 1) layers.push(read("lastRow"));
      if (first && row === 0) layers.push(read("firstRow"));
      const text: TableTextDefaults = {};
      let fill: Fill | undefined;
      for (const layer of layers) {
        const fonts = { ...text.fonts, ...layer.text.fonts };
        Object.assign(text, layer.text);
        if (Object.keys(fonts).length) text.fonts = fonts;
        fill = layer.fill ?? fill;
      }
      cached = { layers, text, ...(fill ? { fill } : {}) };
      rowStyles.set(row, cached);
    }
    if (rowSpan > 1 && (band || first || last))
      styles.warn(
        "unsupported-merged-table-style",
        "Approximated conditional formatting of a merged cell spanning several rows with its first row.",
      );
    const borders: Partial<Record<Side, Line>> = {};
    for (const [index, layer] of cached.layers.entries()) {
      const keys: Record<Side, BorderName> = {
        left: column === 0 ? "left" : "insideV",
        right: column + columnSpan === columns ? "right" : "insideV",
        top: index > 0 || row === 0 ? "top" : "insideH",
        bottom: index > 0 || row + rowSpan === rows ? "bottom" : "insideH",
      };
      for (const side of ["left", "right", "top", "bottom"] as const) {
        const value = layer.borders[keys[side]];
        if (value) borders[side] = value;
      }
    }
    return { ...cached, borders };
  };
}

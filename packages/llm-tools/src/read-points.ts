import {
  type Color,
  type Deck,
  EMU_PER_POINT,
  type FlowLayout,
  memoizeOnSnapshot,
  resolveColor,
  type Slide,
  type SlideElement,
  slideTheme,
  type TextBody,
  type Theme,
} from "@ptica/core/engine";

/** A length in points, from EMU. points() of the core converts the other way. */
export const pt = (emu: number) => emu / EMU_PER_POINT;
const uniform = <T>(values: T[]): T | undefined => (values.length && values.every((v) => v === values[0]) ? values[0] : undefined);
/** 参照（テーマ色・濃淡）のまま揃っているときだけ返す。 */
const uniformColor = (values: Color[]): Color | undefined => {
  const keys = values.map((c) => JSON.stringify(c));
  return values.length && keys.every((k) => k === keys[0]) ? values[0] : undefined;
};

/** 全体・スライドの要約に値を含める独自要素のデータの大きさの上限（JSONの文字数）。要素を指定した読み取りでは省略しない。 */
const CUSTOM_DATA_LIMIT = 4000;
/**
 * The length of the data of a custom element in JSON. It is remembered for data that cannot change, such as the frozen
 * copies in the documents of the Editor, and a move of an element keeps its data, so a large chart is written out once.
 */
const objectLength = memoizeOnSnapshot((data: object) => JSON.stringify(data).length);
const dataLength = (data: unknown) => (typeof data === "object" && data !== null ? objectLength(data) : JSON.stringify(data).length);

/** Whether the view leaves out what an element holds: the cells of a table, or the data of a large custom element. */
export const leavesOut = (el: SlideElement, { cells = true } = {}): boolean =>
  el.type === "table" ? !cells : el.type === "custom" && dataLength(el.data) > CUSTOM_DATA_LIMIT;

/**
 * 要約では既定値の項目を省く（読み取りは会話に残り、毎ターン送り直すため）。省いた項目の値は次のとおりで、
 * read_deckの説明にも同じ値を書く: bold=false、align=left、verticalAlign=top、insets=すべて0、wrap=true、
 * autofit=none、spaceBefore・spaceAfter=0、fill・line=なし、fontTheme=本文（minor）。
 */
export const OMITTED_DEFAULTS = {
  bold: false,
  align: "left",
  verticalAlign: "top",
  wrap: true,
  autofit: "none",
  spaceBefore: 0,
  spaceAfter: 0,
} as const;
const omitDefaults = (result: Record<string, unknown>) => {
  for (const [key, value] of Object.entries(OMITTED_DEFAULTS)) if (result[key] === value) delete result[key];
  for (const key of Object.keys(result)) if (result[key] === undefined) delete result[key];
  return result;
};

/** 本文の文字列と、揃っている文字書式・揃えを要約する。 */
function textSummary(body: TextBody, theme: Theme): Record<string, unknown> {
  const styles = body.paragraphs.flatMap((p) => [p.endStyle, ...p.inlines.map((i) => i.style)]);
  const result: Record<string, unknown> = {
    text: body.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n"),
    fontSize: uniform(styles.map((s) => s.size / 100)),
    bold: uniform(styles.map((s) => s.bold)),
    fontFamily: uniform(
      styles.flatMap((s) =>
        (["latin", "eastAsian"] as const).map((kind) => {
          const font = s.fonts[kind];
          return font.kind === "name" ? font.value : theme.fonts[font.value][kind];
        }),
      ),
    ),
  };
  // 見出しのフォントを参照しているときは、その参照も返す（updateContentのfontFamilyにそのまま渡せる）。
  // 本文（minor）の参照は既定なので省く。
  const fontTheme = uniform(
    styles.flatMap((s) => [s.fonts.latin, s.fonts.eastAsian].map((f) => (f.kind === "theme" ? f.value : undefined))),
  );
  if (fontTheme && fontTheme !== "minor") result.fontTheme = { kind: "theme", value: fontTheme };
  // 色は参照（テーマ色・濃淡）のまま返し、テーマで解決したRGBを併記する。RGBで指定した色は同じ値なので併記しない。
  const color = uniformColor(styles.map((s) => s.color));
  if (color) {
    result.color = color;
    if (color.kind !== "rgb") result.colorRgb = resolveColor(color, theme);
  }
  result.align = uniform(body.paragraphs.map((p) => p.align));
  return omitDefaults(result);
}

/**
 * A slide read acknowledges changes to the whole slide, so show all of its properties.
 * Deck summaries omit table cells and notes. Element reads include even large custom data.
 */
export function readPoints(deck: Deck, slides: Slide[], includeDesigns: boolean | undefined, scope: "deck" | "slide" | "elements") {
  const cells = scope !== "deck";
  const fullData = scope === "elements";
  const layout = (node: FlowLayout, path: number[]): unknown => {
    const dimensions = Object.fromEntries(
      (["x", "y", "width", "height"] as const).flatMap((key) => (node[key] === undefined ? [] : [[key, pt(node[key])]])),
    );
    if (node.type === "element")
      return { type: node.type, elementId: node.elementId, ...dimensions, ...(node.imageMode ? { mode: node.imageMode } : {}) };
    return {
      type: node.type,
      path,
      ...dimensions,
      gap: pt(node.gap),
      padding: pt(node.padding),
      ...(node.widths ? { widths: node.widths } : {}),
      ...(node.columns !== undefined ? { columns: node.columns } : {}),
      children: node.children.map((n, i) => layout(n, [...path, i])),
    };
  };
  const element = (el: SlideElement, theme: Theme): unknown => {
    const result: Record<string, unknown> = {
      elementId: el.id,
      type: el.type,
      x: pt(el.frame.x),
      y: pt(el.frame.y),
      width: pt(el.frame.cx),
      height: pt(el.frame.cy),
      ...(el.frame.rot ? { rotation: el.frame.rot / 60000 } : {}),
    };
    if (el.type === "group") result.children = el.children.map((el) => element(el, theme));
    if (el.type === "shape" && el.text) {
      const body = el.text;
      Object.assign(result, textSummary(body, theme));
      result.verticalAlign = body.anchor;
      // 内側の余白は、どれかの辺が0でなければ4辺とも返す。
      if (Object.values(body.insets).some((value) => value !== 0))
        result.insets = Object.fromEntries(Object.entries(body.insets).map(([key, value]) => [key, pt(value)]));
      result.wrap = body.wrap;
      result.autofit = body.autofit.kind;
      for (const key of ["lineSpacing", "spaceBefore", "spaceAfter"] as const)
        result[key] = uniform(body.paragraphs.map((p) => (p[key].kind === "points" ? p[key].value / 100 : undefined)));
      omitDefaults(result);
    }
    if (el.type === "shape" && el.connections) result.connections = el.connections;
    if (el.type === "table" && cells) {
      result.columnWidths = el.columns.map((c) => pt(c.width));
      result.rowHeights = el.rows.map((r) => pt(r.height));
      // セルはIDと本文を返し、書式は揃っているものだけを併記する（setPlainTextのcellIdにそのまま使える）。
      const cellViews: Record<string, unknown>[] = el.cells.map((cell) =>
        omitDefaults({
          cellId: cell.id,
          row: cell.row,
          column: cell.column,
          ...(cell.rowSpan > 1 ? { rowSpan: cell.rowSpan } : {}),
          ...(cell.columnSpan > 1 ? { columnSpan: cell.columnSpan } : {}),
          ...textSummary(cell.text, theme),
          verticalAlign: cell.text.anchor,
        }),
      );
      // 全セルで揃っている書式はcellStyleに一度だけ書き、各セルには異なる値だけを残す。
      const common: Record<string, unknown> = {};
      for (const key of ["fontSize", "bold", "fontFamily", "fontTheme", "color", "colorRgb", "align", "verticalAlign"]) {
        const values = cellViews.map((cell) => JSON.stringify(cell[key]));
        if (cellViews.length > 1 && cellViews[0]![key] !== undefined && values.every((v) => v === values[0])) {
          common[key] = cellViews[0]![key];
          for (const cell of cellViews) delete cell[key];
        }
      }
      if (Object.keys(common).length) result.cellStyle = common;
      result.cells = cellViews;
    }
    if (el.type === "custom") {
      // 拡張の値はsetCustomDataにそのまま渡せる。全体・スライドの要約で大きい値を省いたときは、読み方を示す。
      const chars = fullData ? 0 : dataLength(el.data);
      result.custom = {
        extension: el.extension,
        dataVersion: el.dataVersion,
        ...(chars <= CUSTOM_DATA_LIMIT
          ? { data: el.data }
          : { dataChars: chars, read: { tool: "read_deck", arguments: { elementIds: [el.id] } } }),
      };
    }
    if (el.type === "shape") {
      // 塗りなし・線なしは既定なので省く。
      if (el.fill.kind === "gradient") result.gradient = el.fill;
      else if (el.fill.kind === "pattern") result.pattern = el.fill;
      else if (el.fill.kind === "image") result.imageFill = el.fill;
      else if (el.fill.kind === "solid") {
        result.fill = el.fill.color;
        if (el.fill.color.kind !== "rgb") result.fillRgb = resolveColor(el.fill.color, theme);
      }
    }
    if ("line" in el && el.line.kind === "solid")
      result.line = {
        width: pt(el.line.width),
        color: el.line.color,
        ...(el.line.color.kind !== "rgb" ? { rgb: resolveColor(el.line.color, theme) } : {}),
      };
    if (el.placeholder) result.placeholder = el.placeholder.kind;
    return result;
  };
  return {
    slideSize: { width: pt(deck.slideSize.cx), height: pt(deck.slideSize.cy) },
    slides: slides.map((slide) => {
      const { elements, layout: flow, notes, ...properties } = slide;
      return {
        ...(scope === "elements" ? { id: slide.id } : properties),
        ...(cells && notes ? { notes } : {}),
        elements: elements.map((el) => element(el, slideTheme(deck, slide))),
        ...(flow ? { layout: layout(flow, []) } : {}),
      };
    }),
    // 原本もaddDesignContent・updateDesignContentと同じptで読めるようにする。
    ...(includeDesigns
      ? {
          designs: [
            ...(deck.masters ?? []).map((m) => ({ id: m.id, kind: "master", theme: m.theme ?? deck.theme, elements: m.elements })),
            ...(deck.masterLayouts ?? []).map((l) => ({
              id: l.id,
              kind: "layout",
              masterId: l.masterId,
              theme: deck.masters?.find((m) => m.id === l.masterId)?.theme ?? deck.theme,
              elements: l.elements,
            })),
          ].map(({ theme, elements, ...design }) => ({ ...design, elements: elements.map((el) => element(el, theme)) })),
        }
      : {}),
  };
}

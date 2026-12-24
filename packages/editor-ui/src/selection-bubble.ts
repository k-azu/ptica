import {
  applyColorEdit,
  applyFillEdit,
  applyLineEdit,
  type Color,
  type Deck,
  type Fill,
  isLineGeometry,
  type PaintEdit,
  type Paragraph,
  resolveColor,
  type SlideElement,
  type TextBody,
  type TextStyle,
  type TextStylePatch,
} from "@ptica/core/engine";
import { COLOR_DISPLAY_EVENT, colorEdit, enableColorAlpha, markColorMixed } from "./color-picker.ts";
import {
  attachPopover,
  glyph,
  iconButton,
  iconSegments,
  iconToggle,
  type PropertyIconName,
  propertyIcon,
  TEXT_ALIGN_ITEMS,
  TEXT_ANCHOR_ITEMS,
} from "./icon-controls.ts";
import { decoratePropertyControls } from "./property-controls.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { fillEdit, lineEdit, lineFields } from "./shape-properties.ts";
import { OPAQUE } from "./units.ts";

interface SelectionBubbleContext {
  element: SlideElement;
  /** テーマを解決済みの文書。色の表示とテーマ色の保持に使う。 */
  deck: Deck;
  /** 文字を持つ選択（図形・表のセル）のときだけ渡す。 */
  text?: { style: TextStyle; paragraph: Paragraph; body: TextBody; mixed: ReadonlySet<string> } | undefined;
  apply: ApplyEdit;
  /** 表の構造の操作（行高の調整・セルの結合・行列の追加など）。表を選んだときだけ渡す。 */
  tableActions?: readonly BubbleAction[];
  /** Fill and borders of the selected cells, or of every cell when none are selected. Given only for a table. */
  tableCells?: TableCellControls;
  formatText(style: TextStylePatch, paragraph?: Partial<Omit<Paragraph, "inlines" | "endStyle">>, anchor?: TextBody["anchor"]): void;
  /** 文字の色をランごとに置き換える。色と不透明度の片方だけの変更で、もう片方を揃えないために使う。 */
  formatTextColor(map: (color: Color) => Color): void;
}

export interface TableCellControls {
  /** The fill the swatch shows, and whether the cells differ in it. */
  fill: { value: Fill; mixed: boolean };
  setFill(edit: PaintEdit): void;
  /** The color of the line the border buttons draw. */
  borderColor: Color;
  /** Changes the color of the line to draw. No border changes until a border button is pressed. */
  setBorderColor(edit: PaintEdit): void;
  /** Adds the width and dash of the line to draw and the border buttons to the border options. */
  borderOptions(panel: HTMLElement): void;
}

export interface BubbleAction {
  label: string;
  icon: PropertyIconName;
  run(): void;
  /** 区切りの前に置く（グループの先頭）。 */
  separate?: boolean;
}

/**
 * 選択した要素の上に出す、よく使う書式だけのツールバー。詳しい設定はサイドパネルに残し、
 * ここでは塗り・枠線・線のオプション・文字の主要な書式を1クリックで変えられるようにする。
 * 何も操作できない要素では false を返す。
 */
export function renderSelectionBubble(bubble: HTMLElement, context: SelectionBubbleContext): boolean {
  const doc = bubble.ownerDocument,
    { element: el, deck } = context;
  bubble.replaceChildren();
  const group = (label: string) => {
    const node = doc.createElement("div");
    node.className = "pg-bubble-group";
    node.setAttribute("role", "group");
    node.setAttribute("aria-label", label);
    bubble.append(node);
    return node;
  };
  /** 色見本は、塗りを面、線を枠で示す。入力は残し、図はクリックを通す。 */
  const swatch = (parent: HTMLElement, label: string, color: string, empty: boolean, none: string, ring: boolean) => {
    const wrap = doc.createElement("span");
    wrap.className = ring ? "pg-bubble-swatch-wrap pg-bubble-stroke" : "pg-bubble-swatch-wrap";
    const input = doc.createElement("input");
    input.type = "color";
    input.className = "pg-bubble-swatch";
    input.value = color;
    input.setAttribute("aria-label", label);
    input.dataset.colorNone = none;
    if (empty) input.dataset.empty = "true";
    const svgNode = <K extends keyof SVGElementTagNameMap>(tag: K, attributes: Record<string, string>) => {
      const node = doc.createElementNS("http://www.w3.org/2000/svg", tag);
      for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, value);
      return node;
    };
    const svg = svgNode("svg", { class: "pg-bubble-swatch-preview", viewBox: "0 0 20 20", "aria-hidden": "true" });
    const geometry = ring
      ? { x: "3.5", y: "3.5", width: "13", height: "13", rx: "1.5", "stroke-width": "3" }
      : { x: "2.5", y: "2.5", width: "15", height: "15", rx: "1.5", "stroke-width": "1" };
    const painted = svgNode("rect", { ...geometry, class: "pg-bubble-swatch-color" });
    if (ring) {
      // A line of the same color as the bubble shows by its edge.
      const edge = { x: "1.5", y: "1.5", width: "17", height: "17", rx: "2.5", fill: "none", class: "pg-bubble-swatch-edge" };
      svg.append(svgNode("rect", edge));
    }
    const absent = svgNode("g", { class: "pg-bubble-none" });
    if (!ring) {
      // 20pxの見本内に4px角を並べる。模様に輪郭線を継承させず、マスの境界を濁らせない。
      const id = `pg-checker-${crypto.randomUUID()}`;
      const defs = svgNode("defs", {});
      const pattern = svgNode("pattern", { id, x: "2", y: "2", width: "8", height: "8", patternUnits: "userSpaceOnUse" });
      pattern.append(
        svgNode("rect", { width: "8", height: "8", class: "pg-bubble-checker-light", stroke: "none" }),
        svgNode("path", { d: "M0 0h4v4H0zM4 4h4v4H4z", class: "pg-bubble-checker-dark", stroke: "none" }),
      );
      defs.append(pattern);
      svg.append(defs);
      absent.append(svgNode("rect", { x: "2", y: "2", width: "16", height: "16", rx: "2", fill: `url(#${id})`, stroke: "none" }));
    }
    absent.append(
      svgNode("rect", { ...geometry, class: "pg-bubble-none-outline", fill: "none" }),
      svgNode("path", { d: "M3 17 17 3", class: "pg-bubble-none-slash", fill: "none" }),
    );
    const mixed = svgNode("path", { d: "M6 10h8", class: "pg-bubble-mixed", fill: "none" });
    const paint = () => {
      painted.setAttribute("fill", ring ? "none" : input.value);
      painted.setAttribute("stroke", ring ? input.value : "var(--pg-bubble-swatch-border)");
      painted.setAttribute("opacity", String(Number(input.dataset.colorAlpha ?? OPAQUE) / OPAQUE));
      const state = input.dataset.mixed === "true" ? "混在" : input.dataset.empty === "true" ? none : undefined;
      input.title = state ? `${label}（${state}）` : label;
    };
    for (const event of ["input", "change", COLOR_DISPLAY_EVENT]) input.addEventListener(event, paint);
    paint();
    svg.append(painted, absent, mixed);
    wrap.append(input, svg);
    parent.append(wrap);
    return input;
  };
  const isShape = el.type === "shape";
  const isLine = isShape && isLineGeometry(el.geometry);
  if (isShape || el.type === "image") {
    const style = group("塗りと線");
    if (isShape && !isLine) {
      const fill = el.fill;
      const input = swatch(
        style,
        "塗りつぶし色",
        fill.kind === "solid" ? `#${resolveColor(fill.color, deck.theme)}` : "#FFFFFF",
        fill.kind === "none",
        "塗りなし",
        false,
      );
      enableColorAlpha(input, fill.kind === "solid" ? fill.color : undefined);
      input.addEventListener("change", (event) => {
        const edit = colorEdit(event, input);
        if (edit)
          context.apply(
            fillEdit([el.id], (own) => applyFillEdit(own, edit)),
            "塗りの変更",
          );
      });
    }
    const line = el.line;
    const stroke = swatch(
      style,
      "枠線の色",
      line.kind === "solid" ? `#${resolveColor(line.color, deck.theme)}` : "#000000",
      line.kind === "none",
      "線なし",
      true,
    );
    enableColorAlpha(stroke, line.kind === "solid" ? line.color : undefined);
    stroke.addEventListener("change", (event) => {
      const edit = colorEdit(event, stroke);
      if (edit)
        context.apply(
          lineEdit([el.id], (own) => applyLineEdit(own, edit)),
          "線の変更",
        );
    });
    const options = iconButton(doc, "線のオプション", "lineStyle");
    options.className = "pg-bubble-button";
    const panel = doc.createElement("div");
    panel.setAttribute("role", "dialog");
    panel.setAttribute("aria-label", "線のオプション");
    const fields = new PropertyFields(panel);
    const next = lineFields(fields, line, deck, isLine, {
      color: null,
      width: "線の太さ(pt)",
      none: "線を表示しない",
      dash: "線の種類",
      headEnd: "線の始点",
      tailEnd: "線の終点",
    });
    fields.onChange((event) => context.apply(lineEdit([el.id], next(event)), "線の変更"));
    attachPopover(options, panel);
    style.append(options, panel);
  }
  const cells = context.tableCells;
  if (cells) {
    const style = group("セルの塗りと罫線");
    const fill = cells.fill.value;
    const fillInput = swatch(
      style,
      "セルの塗りつぶし色",
      fill.kind === "solid" ? `#${resolveColor(fill.color, deck.theme)}` : "#FFFFFF",
      fill.kind === "none",
      "塗りなし",
      false,
    );
    enableColorAlpha(fillInput, fill.kind === "solid" ? fill.color : undefined);
    if (cells.fill.mixed) markColorMixed(fillInput);
    fillInput.addEventListener("change", (event) => {
      const edit = colorEdit(event, fillInput);
      if (edit) cells.setFill(edit);
    });
    // The color of the line to draw has no "none": 罫線なし in the options removes lines.
    const stroke = swatch(style, "罫線の色", `#${resolveColor(cells.borderColor, deck.theme)}`, false, "", true);
    enableColorAlpha(stroke, cells.borderColor);
    stroke.addEventListener("change", (event) => {
      const edit = colorEdit(event, stroke);
      if (edit) cells.setBorderColor(edit);
    });
    const options = iconButton(doc, "罫線のオプション", [propertyIcon(doc, "borderAll"), propertyIcon(doc, "chevron")]);
    options.className = "pg-bubble-button";
    const panel = doc.createElement("div");
    panel.setAttribute("role", "dialog");
    panel.setAttribute("aria-label", "罫線のオプション");
    cells.borderOptions(panel);
    attachPopover(options, panel);
    style.append(options, panel);
  }
  const text = context.text;
  if (text) {
    const format = group("文字の書式");
    const size = doc.createElement("input");
    size.type = "number";
    size.className = "pg-bubble-size";
    size.min = "1";
    size.max = "4000";
    // Any size, such as 10.5 pt, as in the format panel. The arrow keys and step buttons still change it by 1 pt.
    size.step = "any";
    if (text.mixed.has("size")) size.placeholder = "混在";
    else size.value = String(text.style.size / 100);
    size.title = "文字の大きさ(pt)";
    size.setAttribute("aria-label", "文字の大きさ(pt)");
    size.addEventListener("change", () => {
      const value = Number(size.value);
      if (size.value.trim() && Number.isFinite(value) && size.checkValidity()) context.formatText({ size: Math.round(value * 100) });
    });
    size.addEventListener("keydown", (event) => {
      if (event.key === "Enter" && !event.isComposing) size.blur();
    });
    format.append(size);
    decoratePropertyControls(format);
    for (const [key, label, glyphText, css, checked] of [
      ["bold", "文字を太字", "B", { fontWeight: "700" }, text.style.bold],
      ["italic", "文字を斜体", "I", { fontStyle: "italic", fontFamily: "Georgia, serif" }, text.style.italic],
      ["underline", "文字に下線", "U", { textDecoration: "underline" }, text.style.underline !== "none"],
    ] as const) {
      const input = doc.createElement("input");
      input.type = "checkbox";
      input.checked = checked;
      input.setAttribute("aria-label", label);
      format.append(input);
      iconToggle(input, glyph(doc, glyphText, css), { keys: key, mixed: text.mixed.has(key === "underline" ? "underlineOn" : key) });
      input.addEventListener("change", () =>
        context.formatText(key === "underline" ? { underline: input.checked ? "single" : "none" } : { [key]: input.checked }),
      );
    }
    const color = doc.createElement("label");
    color.className = "pg-bubble-text-color";
    const mixedColor = text.mixed.has("color");
    color.title = mixedColor ? "文字の色（混在）" : "文字の色";
    color.toggleAttribute("data-mixed", mixedColor);
    const sample = glyph(doc, "A");
    const bar = doc.createElement("span");
    bar.className = "pg-bubble-color-bar";
    const input = doc.createElement("input");
    input.type = "color";
    input.value = `#${resolveColor(text.style.color, deck.theme)}`;
    input.setAttribute("aria-label", "文字の色");
    enableColorAlpha(input, text.style.color);
    const paint = () => {
      bar.style.background = input.value;
      bar.style.opacity = String(Number(input.dataset.colorAlpha) / OPAQUE);
    };
    if (!mixedColor) paint();
    input.addEventListener("input", paint);
    input.addEventListener("change", (event) => {
      const edit = colorEdit(event, input);
      if (edit && edit.kind !== "none") context.formatTextColor((own) => applyColorEdit(own, edit));
    });
    color.append(sample, bar, input);
    format.append(color);
    const alignIcons = [propertyIcon(doc, TEXT_ALIGN_ITEMS[text.paragraph.align].icon), propertyIcon(doc, "chevron")];
    const alignButton = iconButton(doc, "文字の揃え", alignIcons);
    alignButton.className = "pg-bubble-button";
    const alignPanel = doc.createElement("div");
    alignPanel.setAttribute("role", "dialog");
    alignPanel.setAttribute("aria-label", "文字の揃え");
    alignPanel.className = "pg-bubble-align";
    const select = (label: string, values: readonly string[], value: string) => {
      const node = doc.createElement("select");
      node.setAttribute("aria-label", label);
      for (const v of values) {
        const option = doc.createElement("option");
        option.value = option.textContent = v;
        node.append(option);
      }
      node.value = value;
      alignPanel.append(node);
      return node;
    };
    const align = select("文字の横揃え", Object.keys(TEXT_ALIGN_ITEMS), text.paragraph.align);
    iconSegments(align, TEXT_ALIGN_ITEMS);
    align.addEventListener("change", () => context.formatText({}, { align: align.value as Paragraph["align"] }));
    const anchor = select("文字の縦揃え", Object.keys(TEXT_ANCHOR_ITEMS), text.body.anchor);
    iconSegments(anchor, TEXT_ANCHOR_ITEMS);
    anchor.addEventListener("change", () => context.formatText({}, {}, anchor.value as TextBody["anchor"]));
    attachPopover(alignButton, alignPanel);
    format.append(alignButton, alignPanel);
  }
  if (context.tableActions?.length) {
    // 表の構造の操作はキャンバス上で完結させる。よく使う行高・列幅の調整を並べ、残りはメニューに入れる。
    const table = group("表の操作");
    const action = (parent: HTMLElement, item: BubbleAction, withLabel: boolean) => {
      const button = iconButton(doc, item.label, item.icon);
      button.className = withLabel ? "pg-bubble-menu-item" : "pg-bubble-button";
      if (withLabel) {
        const text = doc.createElement("span");
        text.textContent = item.label;
        button.append(text);
      }
      button.onclick = () => {
        item.run();
        button.closest<HTMLElement>("[popover]")?.hidePopover?.();
      };
      parent.append(button);
    };
    const [primary, rest] = [context.tableActions.slice(0, 3), context.tableActions.slice(3)];
    for (const item of primary) action(table, item, false);
    if (rest.length) {
      const more = iconButton(doc, "表の操作", [propertyIcon(doc, "table"), propertyIcon(doc, "chevron")]);
      more.className = "pg-bubble-button";
      const panel = doc.createElement("div");
      panel.setAttribute("role", "dialog");
      panel.setAttribute("aria-label", "表の操作");
      panel.className = "pg-bubble-menu";
      for (const item of rest) {
        if (item.separate && panel.childElementCount) panel.append(doc.createElement("hr"));
        action(panel, item, true);
      }
      attachPopover(more, panel);
      table.append(more, panel);
    }
  }
  return bubble.childElementCount > 0;
}

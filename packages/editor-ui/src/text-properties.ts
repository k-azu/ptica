import type { FontChoiceOptions } from "@ptica/canvas";
import type { Color, Paragraph, TextBody, TextStyle, TextStylePatch, Theme } from "@ptica/core/engine";
import { applyColorEdit, resolveColor, textFontName, underlineFor } from "@ptica/core/engine";
import { colorEdit, enableColorAlpha } from "./color-picker.ts";
import { fontPicker } from "./font-picker.ts";
import { glyph, iconSegments, iconToggle, TEXT_ALIGN_ITEMS, TEXT_ANCHOR_ITEMS } from "./icon-controls.ts";
import { decoratePropertyControls } from "./property-controls.ts";
import { detailsBlock } from "./property-fields.ts";
import { SPACING_UNITS } from "./units.ts";

interface TextPropertyOptions {
  applyVertical?(vertical: NonNullable<TextBody["vertical"]>): void;
  /** この編集欄で選べるフォント。 */
  fonts?: FontChoiceOptions;
  /** 文字の色をランごとに置き換える。色と不透明度の片方だけの変更で、もう片方を揃えないために使う。 */
  applyColor?(map: (color: Color) => Color): void;
  /** 複数の要素・範囲で値が揃っていない項目（size・color・bold・italic・underlineOn・strike・caps）。欄に「混在」と示す。 */
  mixed?: ReadonlySet<string>;
  /** 日本語と欧文のフォントを別々の欄で見せる。同じフォントのときは既定で1つの欄にまとめる。 */
  splitFonts?: boolean;
  onSplitFonts?(split: boolean): void;
}

/** The same form for the text of a shape, of cells and of a selection. It applies only what the person changed. */
export function textProperties(
  parent: HTMLElement,
  /** The format of the text as it is at that moment, which can be newer than the one the fields show. */
  format: () => { style: TextStyle; paragraph: Paragraph; body: TextBody } | null,
  theme: Theme,
  apply: (style: TextStylePatch, paragraph: Partial<Omit<Paragraph, "inlines" | "endStyle">>, anchor?: TextBody["anchor"]) => void,
  options: TextPropertyOptions = {},
): void {
  const drawn = format();
  if (!drawn) return;
  const { style, paragraph, body } = drawn;
  const doc = parent.ownerDocument;
  const section = doc.createElement("section");
  section.className = "pg-fields";
  const heading = doc.createElement("h3");
  heading.textContent = "文字";
  section.append(heading);
  parent.append(section);
  parent = section;
  const fields = new Map<string, HTMLInputElement | HTMLSelectElement>();
  const dirty = new Set<string>();
  const input = (key: string, label: string, value: string, type = "text", caption = label) => {
    const wrap = doc.createElement("label");
    wrap.textContent = caption;
    const field = doc.createElement("input");
    field.type = type;
    field.setAttribute("aria-label", label);
    field.value = value;
    if (type === "checkbox") field.checked = value === "true";
    if (type === "number") {
      // 入力は任意の小数を受け付け、増減ボタンと上下キーは0.1刻みにする。
      field.min = "1";
      field.step = "any";
      field.dataset.increment = "0.1";
    }
    wrap.className = type === "checkbox" ? "pg-field pg-check" : "pg-field";
    field.dataset.fieldKey = key;
    field.addEventListener("input", () => dirty.add(key));
    field.addEventListener("change", () => dirty.add(key));
    wrap.append(field);
    parent.append(wrap);
    fields.set(key, field);
  };
  const select = (key: string, label: string, values: [string, string][], value: string) => {
    const wrap = doc.createElement("label");
    wrap.textContent = label;
    const field = doc.createElement("select");
    field.setAttribute("aria-label", label);
    for (const [key, label] of values) {
      const option = doc.createElement("option");
      option.value = key;
      option.textContent = label;
      field.append(option);
    }
    field.value = value;
    field.dataset.fieldKey = key;
    field.addEventListener("change", () => dirty.add(key));
    wrap.append(field);
    parent.append(wrap);
    fields.set(key, field);
  };
  const font = (script: "latin" | "eastAsian") => textFontName(style, script, theme);
  // 日本語と欧文が同じフォントなら1つの欄にまとめ、分けたいときだけ2つの欄にする。
  const same = font("latin") === font("eastAsian");
  const split = !same || options.splitFonts === true;
  const fontRow = doc.createElement("div");
  fontRow.className = "pg-font-row";
  parent.append(fontRow);
  for (const [key, label] of split
    ? ([
        ["eastAsian", "日本語フォント"],
        ["latin", "欧文フォント"],
      ] as const)
    : ([["fonts", "フォント"]] as const)) {
    const wrap = doc.createElement("label"),
      field = fontPicker(doc, font(key === "fonts" ? "eastAsian" : key), options.fonts);
    wrap.className = "pg-field pg-field-wide";
    wrap.textContent = label;
    field.dataset.fieldKey = key;
    field.setAttribute("aria-label", label);
    field.addEventListener("change", () => dirty.add(key));
    wrap.append(field);
    fontRow.append(wrap);
    fields.set(key, field);
  }
  if (options.onSplitFonts && (same || options.splitFonts)) {
    const toggle = doc.createElement("button");
    toggle.type = "button";
    toggle.className = "pg-link-button";
    toggle.textContent = split ? "フォントを1つにまとめる" : "日本語と欧文を分ける";
    toggle.onclick = () => options.onSplitFonts!(!split);
    fontRow.append(toggle);
  }
  input("size", "文字の大きさ(pt)", String(style.size / 100), "number", "大きさ(pt)");
  input("color", "文字の色", `#${resolveColor(style.color, theme)}`, "color", "色");
  enableColorAlpha(fields.get("color") as HTMLInputElement, style.color);
  input("bold", "太字", String(style.bold), "checkbox");
  input("italic", "斜体", String(style.italic), "checkbox");
  input("underlineOn", "下線", String(style.underline !== "none"), "checkbox");
  input("strike", "取り消し線", String(style.strike), "checkbox");
  const toggles = doc.createElement("div");
  toggles.className = "pg-icon-row";
  for (const [key, text, css, keys] of [
    ["bold", "B", { fontWeight: "700" }, "bold"],
    ["italic", "I", { fontStyle: "italic", fontFamily: "Georgia, serif" }, "italic"],
    ["underlineOn", "U", { textDecoration: "underline" }, "underline"],
    ["strike", "S", { textDecoration: "line-through" }],
  ] as const)
    toggles.append(
      iconToggle(fields.get(key) as HTMLInputElement, glyph(doc, text, css), {
        keys,
        mixed: options.mixed?.has(key) === true,
      }),
    );
  parent.append(toggles);
  select(
    "align",
    "横揃え",
    [
      ["left", "左"],
      ["center", "中央"],
      ["right", "右"],
      ["justify", "両端"],
    ],
    paragraph.align,
  );
  select(
    "anchor",
    "縦揃え",
    [
      ["top", "上"],
      ["middle", "中央"],
      ["bottom", "下"],
    ],
    body.anchor,
  );
  const alignRow = doc.createElement("div");
  alignRow.className = "pg-icon-row";
  const alignLabels = ["align", "anchor"].map((key) => fields.get(key)!.closest("label"));
  alignRow.append(
    iconSegments(fields.get("align") as HTMLSelectElement, TEXT_ALIGN_ITEMS),
    iconSegments(fields.get("anchor") as HTMLSelectElement, TEXT_ANCHOR_ITEMS),
  );
  for (const label of alignLabels) label?.remove();
  parent.append(alignRow);
  input("spacing", "行間", String(paragraph.lineSpacing.value / (paragraph.lineSpacing.kind === "percent" ? 1000 : 100)), "number");
  select(
    "spacingKind",
    "行間の単位",
    [
      ["percent", "%"],
      ["points", "pt"],
    ],
    paragraph.lineSpacing.kind,
  );
  // 値と単位を1つの欄に並べる（単位は欄の右端で切り替える）。
  const spacing = fields.get("spacing")!;
  const spacingLabel = spacing.closest("label")!;
  const unit = fields.get("spacingKind")!;
  unit.closest("label")!.remove();
  unit.classList.add("pg-unit-select");
  spacingLabel.classList.add("pg-unit-field");
  const row = doc.createElement("span");
  row.className = "pg-unit-row";
  spacing.replaceWith(row);
  row.append(spacing, unit);
  if (options.applyVertical)
    select(
      "vertical",
      "文字の方向",
      [
        ["horz", "横書き"],
        ["eaVert", "縦書き"],
        ["vert", "右へ90度回転"],
        ["vert270", "左へ90度回転"],
        ["wordArtVert", "縦積み（左から右）"],
        ["wordArtVertRtl", "縦積み（右から左）"],
        ["mongolianVert", "モンゴル式縦書き"],
      ],
      body.vertical ?? "horz",
    );
  fields.get("vertical")?.closest("label")?.classList.add("pg-field-wide");
  // 文字方向は常に見せ、装飾や間隔の細かい指定を折りたたむ。
  parent = detailsBlock(section, "文字の詳細", "textDetails");
  select(
    "underline",
    "下線の種類",
    [
      ["none", "なし"],
      ["single", "一重"],
      ["double", "二重"],
    ],
    style.underline,
  );
  const baselines: [string, string][] = [
    ["0", "標準"],
    ["30000", "上付き"],
    ["-25000", "下付き"],
  ];
  if (!baselines.some(([value]) => Number(value) === style.baseline))
    baselines.push([String(style.baseline), `${style.baseline > 0 ? "上" : "下"}に${Math.abs(style.baseline) / 1000}%`]);
  select("baseline", "上付き・下付き", baselines, String(style.baseline));
  select(
    "caps",
    "大文字・小型大文字",
    [
      ["none", "元の文字のまま"],
      ["all", "すべて大文字"],
      ["small", "小型大文字"],
    ],
    style.caps ?? "none",
  );
  fields.get("caps")!.closest("label")!.classList.add("pg-field-wide");
  input("characterSpacing", "文字間隔(pt)", String(style.characterSpacing / 100), "number");
  const spacingField = fields.get("characterSpacing") as HTMLInputElement;
  spacingField.min = "-4000";
  spacingField.max = "4000";
  spacingField.step = "any";
  input("link", "リンク(URL)", style.link?.url ?? "", "url");
  const linkField = fields.get("link") as HTMLInputElement;
  linkField.placeholder = "https://…（空欄でリンクを外す）";
  linkField.maxLength = 2048;
  linkField.closest("label")!.classList.add("pg-field-wide");
  parent = section;
  for (const key of options.mixed ?? []) {
    const field = fields.get(key);
    if (!field) continue;
    field.dataset.mixed = "true";
    if (field instanceof doc.defaultView!.HTMLInputElement && field.type === "number") {
      field.value = "";
      field.placeholder = "混在";
    }
    if (field instanceof doc.defaultView!.HTMLSelectElement) {
      const mixed = doc.createElement("option");
      mixed.value = "";
      mixed.textContent = "混在";
      mixed.disabled = true;
      field.prepend(mixed);
      field.value = "";
    }
  }
  decoratePropertyControls(parent);
  parent.addEventListener("change", (event) => {
    if (event.target === fields.get("vertical")) {
      dirty.delete("vertical");
      options.applyVertical?.(fields.get("vertical")!.value as NonNullable<TextBody["vertical"]>);
      return;
    }
    const edit = colorEdit(event, fields.get("color") as HTMLInputElement);
    if (edit && edit.kind !== "none") {
      dirty.delete("color");
      const own = format();
      if (options.applyColor) options.applyColor((color) => applyColorEdit(color, edit));
      else if (own) apply({ color: applyColorEdit(own.style.color, edit) }, {});
      return;
    }
    const changed = new Set(
      [...dirty].filter((key) => {
        const field = fields.get(key)!;
        return (
          field.checkValidity() &&
          (!(field instanceof doc.defaultView!.HTMLInputElement) ||
            field.type !== "number" ||
            (field.value.trim() !== "" && Number.isFinite(Number(field.value))))
        );
      }),
    );
    const own = format();
    if (!changed.size || !own) return;
    const value = (key: string) => fields.get(key)!.value;
    const patch: TextStylePatch = {},
      props: Partial<Omit<Paragraph, "inlines" | "endStyle">> = {};
    if (changed.has("fonts"))
      patch.fonts = { latin: { kind: "name", value: value("fonts") }, eastAsian: { kind: "name", value: value("fonts") } };
    else if (changed.has("latin") || changed.has("eastAsian"))
      patch.fonts = {
        ...(changed.has("latin") ? { latin: { kind: "name" as const, value: value("latin") } } : {}),
        ...(changed.has("eastAsian") ? { eastAsian: { kind: "name" as const, value: value("eastAsian") } } : {}),
      };
    if (changed.has("size")) patch.size = Math.round(Number(value("size")) * 100);
    for (const key of ["bold", "italic", "strike"] as const)
      if (changed.has(key)) patch[key] = (fields.get(key) as HTMLInputElement).checked;
    if (changed.has("baseline")) patch.baseline = Number(value("baseline"));
    if (changed.has("caps")) patch.caps = value("caps") as NonNullable<TextStyle["caps"]>;
    if (changed.has("characterSpacing")) patch.characterSpacing = Math.round(Number(value("characterSpacing")) * 100);
    if (changed.has("link")) patch.link = value("link").trim() ? { url: value("link").trim() } : null;
    if (changed.has("underline")) patch.underline = value("underline") as TextStyle["underline"];
    else if (changed.has("underlineOn")) patch.underline = underlineFor(own.style, (fields.get("underlineOn") as HTMLInputElement).checked);
    if (changed.has("align")) props.align = value("align") as Paragraph["align"];
    // A new unit keeps the number, of the paragraph as it is by now unless the person typed another.
    const kind = value("spacingKind") as "percent" | "points";
    const { lineSpacing } = own.paragraph;
    if (changed.has("spacing")) props.lineSpacing = { kind, value: Math.round(Number(value("spacing")) * SPACING_UNITS[kind]) };
    else if (changed.has("spacingKind") && fields.get("spacing")!.checkValidity())
      props.lineSpacing = { kind, value: Math.round((lineSpacing.value / SPACING_UNITS[lineSpacing.kind]) * SPACING_UNITS[kind]) };
    apply(patch, props, changed.has("anchor") ? (value("anchor") as TextBody["anchor"]) : undefined);
  });
}

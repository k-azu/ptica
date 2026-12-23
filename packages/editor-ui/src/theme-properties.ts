import type { FontChoiceOptions } from "@ptica/canvas";
import type { Theme } from "@ptica/core/engine";
import { THEME_COLOR_LABELS } from "./color-picker.ts";
import { PropertyFields } from "./property-fields.ts";

/**
 * 配色とフォント。適用先は範囲の階層（文書・マスター）で示すので、ここでは説明文を置かない。
 * 色の見本を並べ、フォントは見出し・本文を先に見せる。テーマ名は詳細に入れる。
 */
export function themeProperties(
  parent: HTMLElement,
  theme: Theme,
  /** Applies an edit to the theme as it is at that moment, which can be newer than the one the fields show. */
  apply: (edit: (theme: Theme) => Theme) => void,
  title = "配色・フォント",
  fonts: FontChoiceOptions = {},
): void {
  const fields = new PropertyFields(parent, title, fonts);
  fields.parent.dataset.section = "theme";
  // 配色は見本を並べ、名前はツールチップと読み上げに持たせる（12色を2列で並べると縦に長くなる）。
  const colors = parent.ownerDocument.createElement("div");
  colors.className = "pg-theme-colors";
  colors.setAttribute("role", "group");
  colors.setAttribute("aria-label", "配色");
  fields.parent.append(colors);
  for (const [key, value] of Object.entries(theme.colors)) {
    const label = THEME_COLOR_LABELS[key as keyof Theme["colors"]];
    const wrap = fields.input(key, label, `#${value}`, "color").closest("label")!;
    for (const node of [...wrap.childNodes]) if (node.nodeType === 3) node.remove();
    wrap.title = label;
    wrap.classList.add("pg-theme-swatch");
    colors.append(wrap);
  }
  for (const role of ["major", "minor"] as const)
    for (const script of ["latin", "eastAsian"] as const)
      fields.font(
        `${role}.${script}`,
        `${role === "major" ? "見出し" : "本文"} ${script === "latin" ? "欧文" : "日本語"}フォント`,
        theme.fonts[role][script],
      );
  fields.details("テーマの詳細", "themeDetails");
  fields.input("name", "テーマ名", theme.name);
  fields.onChange(() => apply(edit));
  const edit = (own: Theme): Theme => {
    const next: Theme = {
      ...own,
      colors: { ...own.colors },
      fonts: { major: { ...own.fonts.major }, minor: { ...own.fonts.minor } },
    };
    if (fields.dirty.has("name")) next.name = fields.value("name");
    for (const key of Object.keys(next.colors) as (keyof Theme["colors"])[])
      if (fields.dirty.has(key)) next.colors[key] = fields.value(key).slice(1).toUpperCase();
    for (const role of ["major", "minor"] as const)
      for (const script of ["latin", "eastAsian"] as const)
        if (fields.dirty.has(`${role}.${script}`)) next.fonts[role][script] = fields.value(`${role}.${script}`);
    return next;
  };
}

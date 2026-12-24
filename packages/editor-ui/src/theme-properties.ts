import type { FontChoiceOptions } from "@ptica/canvas";
import type { Theme } from "@ptica/core/engine";
import { THEME_COLOR_LABELS } from "./color-field.ts";
import { PropertyFields } from "./property-fields.ts";

/** Applies an edit to the theme as it is at that moment, which can be newer than the one the fields show. */
type ApplyTheme = (edit: (theme: Theme) => Theme) => void;

/** The colors of the theme as samples, which name themselves in a tooltip and to a screen reader. */
export function themeColorFields(parent: HTMLElement, theme: Theme, apply: ApplyTheme): void {
  const fields = new PropertyFields(parent);
  const colors = fields.row("", () => {
    for (const [key, value] of Object.entries(theme.colors))
      fields.color(key, THEME_COLOR_LABELS[key as keyof Theme["colors"]], { kind: "rgb", value }, theme, { opaque: true });
  });
  colors.classList.add("pg-theme-colors");
  colors.setAttribute("aria-label", "配色");
  fields.onChange(() =>
    apply((own) => {
      const next = { ...own.colors };
      for (const key of Object.keys(next) as (keyof Theme["colors"])[])
        if (fields.dirty.has(key)) next[key] = fields.value(key).slice(1).toUpperCase();
      return { ...own, colors: next };
    }),
  );
}

export const themeFontSummary = ({ fonts }: Theme): string => [...new Set([fonts.major.eastAsian, fonts.minor.eastAsian])].join("・");

const ROLES = [
  ["major", "見出し"],
  ["minor", "本文"],
] as const;
/** The fonts of headings and of the text. One field changes both scripts until they have fonts of their own. */
export function themeFontFields(parent: HTMLElement, theme: Theme, apply: ApplyTheme, fonts: FontChoiceOptions = {}): void {
  const fields = new PropertyFields(parent, undefined, fonts);
  const split = ROLES.some(([role]) => theme.fonts[role].latin !== theme.fonts[role].eastAsian);
  for (const [role, name] of ROLES)
    fields.font(`${role}.eastAsian`, `${name} 日本語フォント`, theme.fonts[role].eastAsian, { caption: name });
  if (!split) fields.details("欧文を分ける", "latinFonts");
  for (const [role, name] of ROLES)
    fields.font(`${role}.latin`, `${name} 欧文フォント`, theme.fonts[role].latin, { caption: `${name}欧文` });
  fields.onChange(() =>
    apply((own) => {
      const next = { major: { ...own.fonts.major }, minor: { ...own.fonts.minor } };
      for (const [role] of ROLES) {
        if (fields.dirty.has(`${role}.eastAsian`)) {
          next[role].eastAsian = fields.value(`${role}.eastAsian`);
          if (!split) next[role].latin = next[role].eastAsian;
        }
        if (fields.dirty.has(`${role}.latin`)) next[role].latin = fields.value(`${role}.latin`);
      }
      return { ...own, fonts: next };
    }),
  );
}

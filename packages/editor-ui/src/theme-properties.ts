import type { Theme } from "@ptica/core/engine";
import { THEME_COLOR_LABELS } from "./color-field.ts";
import type { FontSources } from "./font-picker.ts";
import { PropertyFields } from "./property-fields.ts";
import { COLOR_SETS, colorSetName, FONT_SETS, fontSetName } from "./theme-sets.ts";

/** Applies an edit to the theme as it is at that moment, which can be newer than the one the fields show. */
type ApplyTheme = (edit: (theme: Theme) => Theme) => void;

/** The value of the list of sets for a theme that has values of its own. */
const OWN = "own";
const SET_FIELD = { caption: "組", unlisted: "この文書" };
const setOptions = (sets: ReadonlyMap<string, unknown>) => [...sets.keys()].map((name) => [name, name] as const);

/** The accents of a set, side by side. */
function accentPicture(doc: Document, colors: Theme["colors"]): Node {
  const picture = doc.createElement("span");
  picture.className = "pg-set-picture";
  for (const name of ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"] as const)
    picture.appendChild(doc.createElement("i")).style.background = `#${colors[name]}`;
  return picture;
}

/** A set of colors, and the colors of the theme as samples, which name themselves in a tooltip and to a screen reader. */
export function themeColorFields(parent: HTMLElement, theme: Theme, apply: ApplyTheme): void {
  const fields = new PropertyFields(parent);
  fields.select("set", "配色の組", setOptions(COLOR_SETS), colorSetName(theme.colors) ?? OWN, {
    ...SET_FIELD,
    picture: (value, doc) => accentPicture(doc, COLOR_SETS.get(value) ?? theme.colors),
  });
  const colors = fields.row("", () => {
    for (const [key, value] of Object.entries(theme.colors))
      fields.color(key, THEME_COLOR_LABELS[key as keyof Theme["colors"]], { kind: "rgb", value }, theme, { opaque: true });
  });
  colors.classList.add("pg-theme-colors");
  colors.setAttribute("aria-label", "配色");
  fields.onChange(() =>
    apply((own) => {
      const set = fields.dirty.has("set") && COLOR_SETS.get(fields.value("set"));
      if (set) return { ...own, colors: { ...set } };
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
/** A set of fonts, and the fonts of headings and of the text. One field changes both scripts until they have fonts of their own. */
export function themeFontFields(parent: HTMLElement, theme: Theme, apply: ApplyTheme, fonts: FontSources = {}): void {
  const fields = new PropertyFields(parent, undefined, fonts);
  fields.select("set", "フォントの組", setOptions(FONT_SETS), fontSetName(theme.fonts) ?? OWN, SET_FIELD);
  const split = ROLES.some(([role]) => theme.fonts[role].latin !== theme.fonts[role].eastAsian);
  for (const [role, name] of ROLES)
    fields.font(`${role}.eastAsian`, `${name} 日本語フォント`, theme.fonts[role].eastAsian, { caption: name });
  if (!split) fields.details("欧文を分ける", "latinFonts");
  for (const [role, name] of ROLES)
    fields.font(`${role}.latin`, `${name} 欧文フォント`, theme.fonts[role].latin, { caption: `${name}欧文` });
  fields.onChange(() =>
    apply((own) => {
      const set = fields.dirty.has("set") && FONT_SETS.get(fields.value("set"));
      if (set) return { ...own, fonts: { major: { ...set.major }, minor: { ...set.minor } } };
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

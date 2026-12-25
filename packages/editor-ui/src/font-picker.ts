// The fonts that a field offers: those of the theme, those that the document uses, and those of the catalog.
import { type FontChoice, type FontChoiceOptions, getFontChoices } from "@ptica/canvas";
import type { TextStyle, Theme } from "@ptica/core/app-api";
import { cssFontFamily } from "@ptica/renderer/adapter";

/** Where the fonts come from. */
export interface FontSources extends FontChoiceOptions {
  /** The fonts that the document names. */
  used?(): Iterable<string>;
}
export interface FontFieldOptions {
  /** Offers to follow the fonts of the theme, by the names that they have for the script. */
  readonly theme?: { readonly fonts: Theme["fonts"]; readonly script: "latin" | "eastAsian" };
  /** Offers to have no font of its own, by this name. Its value is "". */
  readonly inherit?: string;
  /** What the field says while no single font holds. */
  readonly instead?: string | undefined;
}

type FontRef = TextStyle["fonts"]["latin"];
const ROLES = [
  ["major", "見出し"],
  ["minor", "本文"],
] as const;
const THEME_VALUES: ReadonlyMap<string, FontRef> = new Map(ROLES.map(([value]) => [`+${value}`, { kind: "theme", value }]));
/** The font of a value of the field. PowerPoint too writes the fonts of the theme as names that start with +. */
export const fontOf = (value: string): FontRef => THEME_VALUES.get(value) ?? { kind: "name", value };
export const fontValue = (font: FontRef): string => (font.kind === "theme" ? `+${font.value}` : font.value);

/** value is that of the font, as fontValue gives it, or undefined for none. Fills the select in the order of the document's fonts, those in use, then Japanese and Latin ones. */
export function fontPicker(
  doc: Document,
  value: string | undefined,
  sources: FontSources = {},
  { theme, inherit, instead }: FontFieldOptions = {},
): HTMLSelectElement {
  const select = doc.createElement("select");
  select.dataset.pticaFont = "true";
  const add = (parent: HTMLElement, value: string, label: string, family?: string) => {
    const option = doc.createElement("option");
    option.value = value;
    option.textContent = label;
    if (family) option.style.fontFamily = cssFontFamily(family);
    parent.append(option);
    return option;
  };
  const group = (label: string, fill: (parent: HTMLElement) => void) => {
    const node = doc.createElement("optgroup");
    node.label = label;
    fill(node);
    if (node.children.length) select.append(node);
  };

  const fill = (choices: readonly FontChoice[]) => {
    const { value } = select;
    select.replaceChildren();
    if (instead !== undefined) add(select, "-", instead).disabled = true;
    if (inherit !== undefined) add(select, "", inherit);
    if (theme)
      group("文書のフォント", (parent) => {
        for (const [role, name] of ROLES) {
          const family = theme.fonts[role][theme.script];
          add(parent, `+${role}`, `${name}（${family}）`, family);
        }
      });
    const used = names();
    group("使っているもの", (parent) => {
      for (const family of used) {
        const choice = choices.find((own) => own.family === family);
        const missing = choice?.status === "unavailable";
        const option = add(parent, family, missing ? `${family}（この PC にない）` : family, missing ? undefined : family);
        if (choice?.supported === false)
          option.title = "対応フォントの一覧にないので、ほかの PC では別のフォントで表示されることがあります";
      }
    });
    for (const [script, label] of [
      ["eastAsian", "日本語"],
      ["latin", "欧文"],
    ] as const)
      group(label, (parent) => {
        for (const { family, status, ...own } of choices)
          if (own.script === script && status !== "unavailable" && !used.has(family)) add(parent, family, family, family);
      });
    select.value = value;
  };
  /** The fonts in use, without those that the theme already names. */
  const names = (): Set<string> => {
    const used = new Set(sources.used?.());
    if (theme) for (const [role] of ROLES) for (const script of ["latin", "eastAsian"] as const) used.delete(theme.fonts[role][script]);
    if (value && fontOf(value).kind === "name") used.add(value);
    return used;
  };

  const shown = instead === undefined ? (value ?? "") : "-";
  add(select, shown, "");
  select.value = shown;
  fill([]);
  select.setAttribute("aria-busy", "true");
  void getFontChoices(doc, [...names()], sources)
    .then((choices) => {
      if (select.getAttribute("aria-busy") === "true") fill(choices);
    })
    .catch(() => {})
    .finally(() => select.setAttribute("aria-busy", "false"));
  return select;
}

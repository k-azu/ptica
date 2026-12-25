import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

const canvasCss = readFileSync("packages/canvas/canvas.css", "utf8");
const editorCss = readFileSync("packages/editor-ui/style.css", "utf8");

type Rgba = readonly [number, number, number, number];

const hex = (value: string): Rgba => {
  const digits = value.slice(1);
  const full = digits.length < 6 ? [...digits].map((d) => d + d).join("") : digits;
  const [r, g, b, a = 255] = (full.match(/../g) ?? []).map((part) => Number.parseInt(part, 16));
  return [r!, g!, b!, a / 255];
};
const over = (top: Rgba, ground: Rgba): Rgba =>
  [0, 1, 2].map((i) => top[i]! * top[3] + ground[i]! * (1 - top[3])).concat(1) as unknown as Rgba;
const luminance = (color: Rgba) => {
  const [r, g, b] = color.slice(0, 3).map((v) => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
};
const contrast = (a: Rgba, b: Rgba) => {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (hi! + 0.05) / (lo! + 0.05);
};

/** Every rule of the sheet outside an at-rule, as its selector and declarations. */
const rules = (css: string) =>
  [...css.replace(/\/\*.*?\*\//gs, "").matchAll(/([^{}]+)\{([^{}]*)\}/g)].map(([, selector, body]) => ({
    selector: selector!.replace(/\s+/g, " ").trim(),
    declarations: body!
      .split(";")
      .map((declaration) => declaration.split(/:(.*)/s).map((part) => part.replace(/\s+/g, " ").trim()) as [string, string])
      .filter(([name, value]) => name && value),
  }));

const LIGHT = ".pg-theme";
const DARK = "body.vscode-dark .pg-theme, .pg-presentation";
const HIGH_CONTRAST = "body.vscode-high-contrast .pg-theme";
/** The blocks of the token table that apply in each theme, the last of which wins. */
const THEMES = {
  light: [LIGHT],
  dark: [LIGHT, DARK],
  "high contrast dark": [LIGHT, HIGH_CONTRAST],
  "high contrast light": [LIGHT, HIGH_CONTRAST, "body.vscode-high-contrast-light .pg-theme:not(.pg-presentation)"],
};
type Theme = keyof typeof THEMES;

const table = rules(canvasCss);
const tokens = (theme: Theme): Record<string, string> =>
  Object.assign(
    {},
    ...THEMES[theme].map((selector) => {
      const block = table.find((rule) => rule.selector === selector);
      if (!block) throw new Error(`canvas.css has no block of tokens for ${selector}`);
      return Object.fromEntries(block.declarations);
    }),
  );

/** The arguments of a CSS function, split at its own commas. */
const split = (text: string): string[] => {
  const parts = [""];
  let depth = 0;
  for (const char of text) {
    if (char === "(") depth++;
    if (char === ")") depth--;
    if (char === "," && !depth) parts.push("");
    else parts[parts.length - 1] += char;
  }
  return parts.map((part) => part.trim());
};
/** The color that a value of the table gives with these variables of VS Code, or without any. */
function color(value: string, own: Record<string, string>, vscode: Record<string, string> = {}): Rgba {
  if (value.startsWith("#")) return hex(value);
  const call = /^(var|color-mix)\((.*)\)$/s.exec(value);
  if (!call) throw new Error(`Not a color: ${value}`);
  const args = split(call[2]!);
  if (call[1] === "var") {
    const found = own[args[0]!] ?? vscode[args[0]!] ?? args[1];
    if (!found) throw new Error(`${args[0]} has no value`);
    return color(found, own, vscode);
  }
  const [, first, second] = args;
  const share = Number(/ (\d+)%$/.exec(first!)![1]) / 100;
  const [a, b] = [color(first!.replace(/ \d+%$/, ""), own, vscode), color(second!, own, vscode)];
  return a.map((v, i) => v * share + b[i]! * (1 - share)) as unknown as Rgba;
}

const GROUNDS = ["bg", "surface", "raised", "field", "canvas"];
/** The grounds that each color of text is read on. "selected/bg" is what is selected on the background. */
const TEXT = {
  text: [...GROUNDS, "hover/bg", "hover/surface", "hover/raised", "selected/bg", "selected/surface", "selected/raised", "warning-soft/bg"],
  // On what floats, muted text such as the key of a menu item takes the color of the text under the pointer.
  muted: [...GROUNDS, "hover/bg"],
  "accent-text": ["bg", "surface", "raised", "field", "hover/bg", "selected/bg", "selected/surface", "selected/raised", "selected/field"],
  danger: ["bg", "surface", "raised", "hover/raised"],
  warning: ["bg", "surface", "raised", "warning-soft/bg"],
  "on-primary": ["primary"],
};

const reader = (theme: Theme, vscode: Record<string, string> = {}) => {
  const own = tokens(theme);
  const read = (token: string) => color(own[`--pg-${token}`]!, own, vscode);
  const ground = (name: string) => {
    const [top, below] = name.split("/");
    return below ? over(read(top!), read(below)) : read(top!);
  };
  return (token: string, on: string) => contrast(over(read(token), ground(on)), ground(on));
};
const below = (pairs: [string, readonly string[]][], ratio: number, measure: (token: string, on: string) => number) =>
  pairs.flatMap(([token, grounds]) =>
    grounds.filter((on) => measure(token, on) < ratio).map((on) => `${token} on ${on}: ${measure(token, on).toFixed(2)}`),
  );

describe.each(Object.keys(THEMES) as Theme[])("the %s theme", (theme) => {
  const highContrast = theme.startsWith("high");
  // WCAG asks 4.5:1 of text as small as the editor's (AA), and 7:1 for the person who asked for more contrast (AAA).
  const TEXT_RATIO = highContrast ? 7 : 4.5;

  it("keeps every text readable on every ground it is shown on", () => {
    expect(below(Object.entries(TEXT), TEXT_RATIO, reader(theme))).toEqual([]);
  });

  it("shows the focus ring, icons and what is chosen at 3:1", () => {
    const grounds = ["bg", "surface", "raised", "field", "canvas"];
    const shown = ["focus", "accent-text", "text", "muted", "danger", "warning", ...(highContrast ? ["border", "border-control"] : [])];
    expect(
      below(
        shown.map((token) => [token, grounds]),
        3,
        reader(theme),
      ),
    ).toEqual([]);
  });
});

// Ptica's own colors do not follow VS Code, so they must hold on the grounds of the themes that VS Code ships.
it.each([
  ["Light+", "light", "#ffffff", "#f3f3f3", "#f3f3f3", "#ffffff"],
  ["Light Modern", "light", "#ffffff", "#f8f8f8", "#f8f8f8", "#ffffff"],
  ["Dark+", "dark", "#1e1e1e", "#252526", "#252526", "#3c3c3c"],
  ["Dark Modern", "dark", "#1f1f1f", "#181818", "#202020", "#313131"],
] as const)("keeps Ptica's own colors readable in %s", (_name, theme, editor, sideBar, widget, input) => {
  const measure = reader(theme, {
    "--vscode-editor-background": editor,
    "--vscode-sideBar-background": sideBar,
    "--vscode-editorWidget-background": widget,
    "--vscode-input-background": input,
  });
  const grounds = ["bg", "surface", "raised", "selected/bg", "selected/surface", "selected/raised"];
  expect(below([["accent-text", grounds]], 4.5, measure)).toEqual([]);
  expect(below([["warning", ["bg", "surface", "raised", "warning-soft/bg"]]], 4.5, measure)).toEqual([]);
  expect(below([["focus", ["bg", "surface", "raised", "field", "canvas"]]], 3, measure)).toEqual([]);
});

it("names colors, text sizes, corners and shadows in the token table alone", () => {
  // What stands for the content of a slide keeps its color in every theme: the checkerboard behind a color that lets
  // the slide through, a search hit, the grid and where a color is made. The shade behind a dialog and a mask are black in
  // every theme too.
  const content = [
    ".pg-find-hit",
    ".pg-gradient-track",
    ".pg-color-sample",
    ".pg-color-area",
    ".pg-color-hue",
    ":is(.pg-color-area, .pg-color-hue) > i",
  ];
  const shade = /::backdrop$|^\.pg-slide-markers\[data-overflow|^\.ptica-editor \.pg-primary:hover/;
  const table = /^(\.pg-theme|body\.vscode-[\w-]+ \.pg-theme.*|body\.vscode-dark \.pg-theme, \.pg-presentation)$/;
  const found = [...rules(canvasCss), ...rules(editorCss)]
    .filter(({ selector }) => !table.test(selector) && !content.includes(selector) && !shade.test(selector))
    .flatMap(({ selector, declarations }) =>
      declarations
        .filter(
          ([name, value]) =>
            /#[0-9a-f]{3,8}\b|\b(rgb|hsl)a?\(/i.test(value) ||
            (name === "font-size" && Number.parseFloat(value) < 12) ||
            (name === "font-weight" && value !== "600") ||
            (name === "box-shadow" && !/^(none|var\(--pg-shadow-float\)|0 0 0 [^#]*var\(--pg-[\w-]+\))$/.test(value)),
        )
        .map(([name, value]) => `${selector} { ${name}: ${value} }`),
    );
  expect(found).toEqual([]);
});

it("colors text with the colors for text, not with the accent of the marks on a slide", () => {
  const accent = [...rules(canvasCss), ...rules(editorCss)]
    .filter(({ declarations }) => declarations.some(([, value]) => value.includes("var(--pg-accent)")))
    .map(({ selector }) => selector);
  expect(accent).toEqual([
    ".pg-selection",
    ".pg-connection-start::before",
    ".pg-connection-start:hover::before",
    ".pg-table-band[data-selected], .pg-table-band[data-axis]:hover",
    ".pg-table-add::before, .pg-table-add > span",
    ".pg-table-add::before",
    ".pg-overlay [data-handle]:focus-visible > .cx-mark",
    ".pg-freeform-drawing",
    ".pg-part-outline > .pg-part-line",
    ".pg-compare-changed",
    "::highlight(pg-link-words)",
  ]);
});

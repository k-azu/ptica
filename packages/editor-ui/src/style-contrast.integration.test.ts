import { readFileSync } from "node:fs";
import { expect, it } from "vitest";

// WCAG AA asks 4.5:1 for text under 18pt; the editor's text is 10-12px.
const AA = 4.5;
const css = readFileSync("packages/editor-ui/style.css", "utf8");

type Rgb = readonly [number, number, number];

const hex = (value: string): Rgb => {
  const digits = value.replace("#", "");
  const full = digits.length === 3 ? [...digits].map((d) => d + d).join("") : digits;
  return [0, 2, 4].map((i) => Number.parseInt(full.slice(i, i + 2), 16)) as unknown as Rgb;
};
const mix = (a: Rgb, b: Rgb, share: number): Rgb => a.map((v, i) => v * share + b[i]! * (1 - share)) as unknown as Rgb;
const luminance = (rgb: Rgb) => {
  const [r, g, b] = rgb.map((v) => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
};
const contrast = (a: Rgb, b: Rgb) => {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (hi! + 0.05) / (lo! + 0.05);
};

// The light colors are the fallbacks the playground uses; VS Code supplies its own through --vscode-* variables.
const fallback = (name: string) => {
  const match = new RegExp(`--${name}: (?:var\\(--vscode-[\\w-]+, )?(#[0-9a-f]{3,6})`).exec(css);
  if (!match) throw new Error(`style.css has no light value for --${name}`);
  return hex(match[1]!);
};
// --pg-selected is the accent at 12% over the background.
const selected = (background: Rgb) => mix(fallback("pg-accent"), background, 0.12);

it("keeps muted text at 4.5:1 on every light surface", () => {
  for (const surface of ["pg-bg", "pg-surface", "pg-field"]) {
    expect(contrast(fallback("pg-muted"), fallback(surface)), surface).toBeGreaterThanOrEqual(AA);
  }
});

it("keeps accent text at 4.5:1 on the light background and on a selected item", () => {
  const text = fallback("pg-accent-text");
  for (const surface of ["pg-bg", "pg-surface", "pg-field"]) {
    expect(contrast(text, fallback(surface)), surface).toBeGreaterThanOrEqual(AA);
    expect(contrast(text, selected(fallback(surface))), `selected on ${surface}`).toBeGreaterThanOrEqual(AA);
  }
});

// The dark themes mix a color with white: --name: color-mix(in srgb, <color> N%, #fff).
const darkValue = (name: string, base: (color: string) => Rgb) => {
  const match = new RegExp(`--${name}: color-mix\\(in srgb, ([^ ]+) (\\d+)%, (#[0-9a-f]{3,6})\\)`).exec(css);
  if (!match) throw new Error(`style.css has no dark value for --${name}`);
  return mix(base(match[1]!), hex(match[3]!), Number(match[2]) / 100);
};
// Editor and side bar backgrounds of Dark+, Dark Modern and High Contrast.
const DARK_BACKGROUNDS = ["#1e1e1e", "#252526", "#1f1f1f", "#181818", "#000000"];

it("keeps accent text at 4.5:1 in VS Code's dark themes", () => {
  const text = darkValue("pg-accent-text", () => fallback("pg-accent"));
  for (const background of DARK_BACKGROUNDS) {
    expect(contrast(text, hex(background)), background).toBeGreaterThanOrEqual(AA);
    expect(contrast(text, selected(hex(background))), `selected on ${background}`).toBeGreaterThanOrEqual(AA);
  }
});

it("keeps error text at 4.5:1 in the light and the dark themes", () => {
  for (const surface of ["pg-bg", "pg-surface", "pg-field"]) {
    expect(contrast(fallback("pg-danger"), fallback(surface)), surface).toBeGreaterThanOrEqual(AA);
  }
  const dark = darkValue("pg-danger", hex);
  for (const background of DARK_BACKGROUNDS) expect(contrast(dark, hex(background)), background).toBeGreaterThanOrEqual(AA);
});

it("keeps white text on the accent at 4.5:1, the primary button and the AI tab's count included", () => {
  // Each rule block that sets white text over the accent, so a darker hover background cannot stand in for it.
  const rules = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)].filter(
    ([, , body]) => body!.includes("color: #fff;") && /background: [^;]*var\(--pg-accent\)/.test(body!),
  );
  expect(rules.map(([, selector]) => selector!.trim())).toEqual([".ptica-editor .pg-primary", ".pg-tab-count"]);
  for (const [, selector, body] of rules) {
    const match = /background: color-mix\(in srgb, var\(--pg-accent\) (\d+)%, (#[0-9a-f]{3,6})\);/.exec(body!);
    const background = match ? mix(fallback("pg-accent"), hex(match[2]!), Number(match[1]) / 100) : fallback("pg-accent");
    expect(contrast(hex("#fff"), background), selector!.trim()).toBeGreaterThanOrEqual(AA);
  }
});

it("colors text with the text variables, not the accent or a fixed red", () => {
  expect(css.match(/(?<![\w-])color: var\(--pg-accent\)/g) ?? []).toEqual([]);
  expect(css.match(/(?<![\w-])color: #d74455/g) ?? []).toEqual([]);
});

/** The declarations of the rule whose selector is exactly `selector`. */
const rule = (selector: string): Record<string, string> => {
  const match = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)].find(([, found]) => found!.replace(/\/\*.*?\*\//gs, "").trim() === selector);
  if (!match) throw new Error(`style.css has no rule ${selector}`);
  return Object.fromEntries(
    match[2]!
      .split(";")
      .map((declaration) => declaration.split(/:(.*)/s).map((part) => part.trim()))
      .filter(([name, value]) => name && value),
  );
};

it("keeps the text and the links of the review's warnings at 4.5:1 in the light and the dark themes", () => {
  // The warnings (B2, B3) keep their light ground in every theme, so a link there cannot take the dark themes' lighter
  // accent text, which is made for a dark ground.
  const warn = rule(".pg-review-warn");
  const ground = hex(warn.background!);
  const own = warn["--pg-accent-text"];
  const links = {
    light: own ? hex(own) : fallback("pg-accent-text"),
    dark: own ? hex(own) : darkValue("pg-accent-text", () => fallback("pg-accent")),
  };
  expect(contrast(hex(warn.color!), ground), "text").toBeGreaterThanOrEqual(AA);
  for (const [theme, link] of Object.entries(links)) expect(contrast(link, ground), `link, ${theme}`).toBeGreaterThanOrEqual(AA);
});

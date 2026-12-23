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

it("keeps the warning beside a button that takes a later edit back at 4.5:1 in the light and the dark themes", () => {
  for (const surface of ["pg-bg", "pg-surface", "pg-field"])
    expect(contrast(fallback("pg-warning"), fallback(surface)), surface).toBeGreaterThanOrEqual(AA);
  const dark = darkValue("pg-warning", hex);
  for (const background of DARK_BACKGROUNDS) expect(contrast(dark, hex(background)), background).toBeGreaterThanOrEqual(AA);
});

it("keeps white text on the accent at 4.5:1 on the primary button", () => {
  // Each rule block that sets white text over the accent, so a darker hover background cannot stand in for it.
  const rules = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)].filter(
    ([, , body]) => body!.includes("color: #fff;") && /background: [^;]*var\(--pg-accent\)/.test(body!),
  );
  expect(rules.map(([, selector]) => selector!.trim())).toEqual([".ptica-editor .pg-primary,\n.pg-review .pg-primary"]);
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

it("reads every text of the changes and of their comparison in a color that is tested here", () => {
  // The text of the lists, the cards, the marks and the bar takes the theme's text, muted, accent or warning color. The
  // accent mark and the chosen side sit on --pg-selected, which the tests above cover.
  const colors = [...css.matchAll(/([^{}]*\.pg-(?:change|changes|compare|pill|zoom|footer-end)[^{}]*)\{([^{}]*)\}/g)].flatMap(
    ([, selector, body]) =>
      [...body!.matchAll(/(?<![\w-])(color|opacity): ([^;]+);/g)].map(([, name, value]) => [
        selector!.trim().split("\n").at(-1),
        name,
        value,
      ]),
  );
  const dimmedTitle = rule(".pg-change-card[data-taken-back] .pg-change-title").color!;
  const dimmed = /^color-mix\(in srgb, var\(--pg-text\) (\d+)%, var\(--pg-bg\)\)$/.exec(dimmedTitle)?.[1];
  // HighlightText is the system's own pair for Highlight, for the person who chose the colors.
  const system = "HighlightText";
  const tested = [dimmedTitle, system, "inherit", "var(--pg-text)", "var(--pg-muted)", "var(--pg-accent-text)", "var(--pg-warning)"];
  expect(colors.length).toBeGreaterThan(8);
  expect(colors.filter(([, name, value]) => (name === "color" ? !tested.includes(value!) : value !== "1"))).toEqual([]);
  // A change that was taken back is dimmed, and its title stays readable, also with the text of Light Modern, Dark+ and
  // Dark Modern.
  for (const [text, bg, surface] of [
    [fallback("pg-text"), fallback("pg-bg"), fallback("pg-surface")],
    ...[
      ["#3b3b3b", "#ffffff", "#f8f8f8"],
      ["#cccccc", "#1e1e1e", "#252526"],
      ["#cccccc", "#1f1f1f", "#181818"],
    ].map((colors) => colors.map(hex)),
  ] as [Rgb, Rgb, Rgb][])
    expect(contrast(mix(text, bg, Number(dimmed) / 100), surface)).toBeGreaterThanOrEqual(AA);
  // The mark has a ground of its own on the cards, which are as light as the fields in some themes.
  const pill = rule(".pg-pill");
  expect(pill.color).toBe("var(--pg-muted)");
  const share = Number(/^color-mix\(in srgb, var\(--pg-muted\) (\d+)%, transparent\)$/.exec(pill.background!)![1]) / 100;
  for (const surface of ["pg-bg", "pg-surface"])
    expect(contrast(fallback("pg-muted"), mix(fallback("pg-muted"), fallback(surface), share)), surface).toBeGreaterThanOrEqual(AA);
  expect(rule(".pg-pill-accent")).toMatchObject({ background: "var(--pg-selected)", color: "var(--pg-accent-text)" });
});

// 対応フォントの一覧と、文書のフォントがPowerPointで置き換わりうるかの診断。
// 描画端末で読み込めるか（描画可否）はブラウザでしか分からないので、ここでは扱わない。

import type { Deck, Theme } from "./drawing-view.ts";
import { fontFamilyNames } from "./font-names.ts";
import { isSnapshot } from "./snapshot.ts";
import type { Diagnostic } from "./validate.ts";

/** 標準で入っている環境。office は Windows・macOS とも Office に付属する（クラウドフォントを含む）。 */
export type FontEnvironment = "windows" | "macos" | "office";
/** 文書を開くと想定するPowerPointの環境。 */
export type PowerPointTarget = "windows" | "macos";

export interface FontCatalogEntry {
  /** 文書に書く名前。 */
  family: string;
  /** OSごとのファミリー名・PostScript名。一覧との照合と、描画端末での読み込みの確認に使う。 */
  aliases?: readonly string[];
  /** 和文フォントは欧文の字形も持つが、選択欄の分類では eastAsian とする。 */
  script: "latin" | "eastAsian";
  category: "sans" | "serif" | "monospace";
  /** 標準で入っている環境。確認できない環境は含めない（診断が警告に倒れる）。 */
  bundled: readonly FontEnvironment[];
}

export type FontCatalog = readonly FontCatalogEntry[];

const entry = (
  family: string,
  script: FontCatalogEntry["script"],
  category: FontCatalogEntry["category"],
  bundled: readonly FontEnvironment[],
  ...aliases: string[]
): FontCatalogEntry => ({ family, ...(aliases.length ? { aliases } : {}), script, category, bundled });

/**
 * 標準の対応フォント。ホストは絞り込み・追加した一覧を渡せる。
 * Noto などの追加フォントはPowerPointの標準環境に無いので、使うと置き換わりの診断を返す。
 */
export const standardFontCatalog: FontCatalog = [
  entry("Arial", "latin", "sans", ["windows", "macos"]),
  entry("Times New Roman", "latin", "serif", ["windows", "macos"]),
  entry("Georgia", "latin", "serif", ["windows", "macos"]),
  entry("Verdana", "latin", "sans", ["windows", "macos"]),
  entry("Courier New", "latin", "monospace", ["windows", "macos"]),
  entry("Aptos", "latin", "sans", ["office"]),
  entry("Aptos Display", "latin", "sans", ["office"]),
  entry("Calibri", "latin", "sans", ["office"]),
  entry("Cambria", "latin", "serif", ["office"]),
  entry("Segoe UI", "latin", "sans", ["windows"]),
  entry("Consolas", "latin", "monospace", ["windows"]),
  entry("Helvetica Neue", "latin", "sans", ["macos"]),
  entry("Helvetica", "latin", "sans", ["macos"]),
  entry("Avenir Next", "latin", "sans", ["macos"], "AvenirNext-Regular"),
  entry("Menlo", "latin", "monospace", ["macos"], "Menlo-Regular"),
  entry("游ゴシック", "eastAsian", "sans", ["windows", "macos"], "Yu Gothic Regular", "YuGothic-Regular", "YuGo-Medium"),
  // macOSの游ゴシックにLightのウエイトがあるかは確かめていない。
  entry("游ゴシック Light", "eastAsian", "sans", ["windows"], "Yu Gothic Light", "YuGothic-Light"),
  entry("游明朝", "eastAsian", "serif", ["windows", "macos"], "YuMincho-Regular", "YuMin-Medium"),
  entry("メイリオ", "eastAsian", "sans", ["windows"], "Meiryo"),
  entry("Meiryo UI", "eastAsian", "sans", ["windows"]),
  entry("Yu Gothic UI", "eastAsian", "sans", ["windows"], "Yu Gothic UI Regular"),
  entry("ＭＳ ゴシック", "eastAsian", "sans", ["windows"], "MS Gothic"),
  entry("ＭＳ Ｐゴシック", "eastAsian", "sans", ["windows"], "MS PGothic"),
  entry("ＭＳ 明朝", "eastAsian", "serif", ["windows"], "MS Mincho"),
  entry("BIZ UDPゴシック", "eastAsian", "sans", ["windows"], "BIZ UDPGothic"),
  entry("BIZ UDP明朝", "eastAsian", "serif", ["windows"], "BIZ UDPMincho"),
  entry("ヒラギノ角ゴシック", "eastAsian", "sans", ["macos"], "Hiragino Sans W3", "HiraginoSans-W3"),
  entry("ヒラギノ角ゴ ProN", "eastAsian", "sans", ["macos"], "Hiragino Kaku Gothic ProN W3", "HiraginoKakuGothicProN-W3"),
  entry("ヒラギノ明朝 ProN", "eastAsian", "serif", ["macos"], "Hiragino Mincho ProN W3", "HiraginoMinchoProN-W3"),
  entry("Noto Sans JP", "eastAsian", "sans", [], "NotoSansJP-Regular"),
  entry("Noto Serif JP", "eastAsian", "serif", [], "NotoSerifJP-Regular"),
  entry("Noto Sans CJK JP", "eastAsian", "sans", [], "NotoSansCJKjp-Regular"),
  entry("Source Han Sans JP", "eastAsian", "sans", [], "SourceHanSansJP-Regular"),
  entry("Noto Sans", "latin", "sans", []),
  entry("Noto Serif", "latin", "serif", []),
  entry("Inter", "latin", "sans", [], "Inter-Regular"),
  entry("Roboto", "latin", "sans", [], "Roboto-Regular"),
  entry("DejaVu Sans", "latin", "sans", []),
  entry("Liberation Sans", "latin", "sans", []),
  entry("Adwaita Sans", "latin", "sans", [], "Adwaita Sans Regular"),
];

/** 文書のフォント名に対応する一覧の項目。大文字・小文字と、OSで異なるファミリー名の違いは同一視する。 */
export function findCatalogFont(catalog: FontCatalog, name: string): FontCatalogEntry | undefined {
  const names = new Set(fontFamilyNames(name.trim()).map((n) => n.toLowerCase()));
  return catalog.find((font) => [font.family, ...(font.aliases ?? [])].some((n) => names.has(n.toLowerCase())));
}

/**
 * 端末などから得たフォントを一覧に足した一覧を返す。一覧に（別名を含めて）あるものと重複は足さない。
 * 別名にはフルネーム・PostScript名を渡す。描画端末での確認（CSSのlocal()）はファミリー名だけでは通らないことがある。
 * 名前だけでは和文・欧文や標準で入っている環境が分からないので、足す項目の分類はホストが決める。
 */
export function extendFontCatalog(
  catalog: FontCatalog,
  fonts: readonly (string | { family: string; aliases?: readonly string[] })[],
  entry: Pick<FontCatalogEntry, "script" | "category"> & Partial<Pick<FontCatalogEntry, "bundled">>,
): FontCatalog {
  const added: FontCatalogEntry[] = [];
  for (const font of fonts) {
    const family = (typeof font === "string" ? font : font.family).trim();
    if (!family || findCatalogFont([...catalog, ...added], family)) continue;
    const aliases =
      typeof font === "string" ? [] : [...new Set(font.aliases?.map((name) => name.trim()).filter((name) => name && name !== family))];
    added.push({
      family,
      ...(aliases.length ? { aliases } : {}),
      script: entry.script,
      category: entry.category,
      bundled: entry.bundled ?? [],
    });
  }
  return added.length ? [...catalog, ...added] : catalog;
}

type Path = (string | number)[];

/** Fonts named in a frozen slide, master or layout, with paths from it. Unchanged parts of a new version reuse them. */
const partFonts = new WeakMap<object, Map<string, Path>>();

/** The fonts named in a slide, master or layout, with the first place of each, relative to it. */
function fontsIn(part: object): Map<string, Path> {
  const cached = partFonts.get(part);
  if (cached) return cached;
  const found = new Map<string, Path>();
  // Only font references (FontRef) have kind "name". Values of the host (metadata and the data of custom elements) are
  // not formatting of the document, so they are skipped.
  const walk = (value: unknown, path: Path): void => {
    if (Array.isArray(value)) {
      value.forEach((item, i) => {
        walk(item, [...path, i]);
      });
      return;
    }
    if (typeof value !== "object" || value === null) return;
    const record = value as Record<string, unknown>;
    if (record.kind === "name" && typeof record.value === "string" && Object.keys(record).length === 2) {
      if (!found.has(record.value)) found.set(record.value, path);
      return;
    }
    for (const [key, child] of Object.entries(record)) {
      if (
        key === "metadata" ||
        key === "theme" ||
        (key === "data" && typeof record.extension === "string" && typeof record.dataVersion === "number")
      )
        continue;
      walk(child, [...path, key]);
    }
  };
  walk(part, []);
  if (isSnapshot(part)) partFonts.set(part, found);
  return found;
}

/**
 * The fonts that the document names, with the first place of each, including the fonts of its themes. The fonts of
 * each frozen slide, master and layout are found once, so checking a new version of a large document takes little
 * time.
 */
export function documentFonts(deck: Deck): Map<string, Path> {
  const found = new Map<string, Path>();
  const add = (name: string, path: Path) => {
    if (!found.has(name)) found.set(name, path);
  };
  const theme = (value: Theme, path: Path) => {
    for (const role of ["major", "minor"] as const)
      for (const script of ["latin", "eastAsian"] as const) add(value.fonts[role][script], [...path, "fonts", role, script]);
  };
  theme(deck.theme, ["theme"]);
  deck.masters?.forEach((master, i) => {
    if (master.theme) theme(master.theme, ["masters", i, "theme"]);
  });
  for (const key of ["slides", "masters", "masterLayouts"] as const)
    (deck[key] ?? []).forEach((part, i) => {
      for (const [name, path] of fontsIn(part)) if (!found.has(name)) found.set(name, [key, i, ...path]);
    });
  return found;
}

export interface FontCheckOptions {
  /** 省略時は standardFontCatalog。 */
  catalog?: FontCatalog;
  /** 文書を開くと想定する環境。省略時は Windows と macOS。 */
  targets?: readonly PowerPointTarget[];
}

export interface FontDiagnostic extends Diagnostic {
  code: "font-not-in-catalog" | "font-not-bundled";
  /** 文書に書かれているフォント名。 */
  font: string;
  /** font-not-bundled で、標準で入っていない環境。 */
  targets?: PowerPointTarget[];
}

const TARGET_NAMES: Record<PowerPointTarget, string> = { windows: "Windows", macos: "macOS" };

/**
 * 文書のフォントが、開く環境で置き換わる可能性を診断する。文書は変えない（フォント名を保てば、元の環境では元の見た目に戻る）。
 * 同じフォントは最初に現れる場所で1件にまとめる。
 */
export function checkFonts(deck: Deck, options: FontCheckOptions = {}): FontDiagnostic[] {
  const catalog = options.catalog ?? standardFontCatalog;
  const targets = options.targets ?? ["windows", "macos"];
  const out: FontDiagnostic[] = [];
  for (const [font, path] of documentFonts(deck)) {
    const found = findCatalogFont(catalog, font);
    if (!found) {
      out.push({
        severity: "warning",
        code: "font-not-in-catalog",
        message: `Font outside the supported catalog: ${font}. The host may substitute another font.`,
        path,
        font,
      });
      continue;
    }
    const missing = targets.filter((target) => !found.bundled.includes(target) && !found.bundled.includes("office"));
    if (missing.length)
      out.push({
        severity: "warning",
        code: "font-not-bundled",
        message: `${font} is not included with PowerPoint on ${missing.map((t) => TARGET_NAMES[t]).join(", ")}. The host may substitute another font.`,
        path,
        font,
        targets: missing,
      });
  }
  return out;
}

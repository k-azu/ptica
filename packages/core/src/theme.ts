import { OperationError } from "./apply.ts";
import { resolveColor } from "./color.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Color, Deck, Theme, ThemeColorName } from "./drawing-view.ts";
import { findSurface, type Surface, surfaceMaster } from "./surface.ts";

/** The theme of the master that a slide or a layout belongs to, or of the document when that master has none. */
export function slideTheme(deck: Deck, surface: Surface): Theme {
  return surfaceMaster(deck, surface)?.theme ?? deck.theme;
}

/**
 * The document with the theme that a slide, a layout or a master uses as its theme, so that theme colors and fonts
 * resolve as there. Returns the document itself when that is the document's theme, or when the document has no such ID.
 */
export function themedDeck(deck: Deck, slideId: string | null): Deck {
  const surface = slideId === null ? undefined : findSurface(deck, slideId);
  const theme = surface ? slideTheme(deck, surface) : deck.theme;
  return theme === deck.theme ? deck : { ...deck, theme };
}

/** Resolve theme color and font references to concrete values so detached content keeps its appearance. */
export function resolveThemeReferences<T>(value: T, theme: Theme): T {
  const isOpaqueExtensionField = (obj: Record<string, unknown>, key: string): boolean =>
    key === "metadata" || (key === "data" && typeof obj.extension === "string" && typeof obj.dataVersion === "number");
  const isBullet = (obj: Record<string, unknown> | undefined): boolean =>
    obj !== undefined && (obj.kind === "char" || obj.kind === "number");
  const resolve = (value: unknown, key = "", parent?: Record<string, unknown>): unknown => {
    if (Array.isArray(value)) return value.map((v) => resolve(v, key));
    if (!value || typeof value !== "object") return value;
    const obj = value as Record<string, unknown>;
    if (obj.kind === "theme" && typeof obj.value === "string") {
      if (Object.hasOwn(theme.colors, obj.value)) return { ...obj, kind: "rgb", value: theme.colors[obj.value as keyof Theme["colors"]] };
      if (obj.value === "major" || obj.value === "minor") {
        if (key === "latin" || key === "eastAsian") return { kind: "name", value: theme.fonts[obj.value][key] };
        if (key === "font" && isBullet(parent)) return { kind: "name", value: theme.fonts[obj.value].latin };
      }
    }
    return Object.fromEntries(Object.entries(obj).map(([k, v]) => [k, isOpaqueExtensionField(obj, k) ? v : resolve(v, k, obj)]));
  };
  return resolve(value) as T;
}

/**
 * 配色・フォントを変更する。masterIdを指定し、そのマスターが独自のテーマを持つ場合はマスターを、
 * それ以外は文書のテーマを変える。スライドの見た目に効くテーマを変えるにはslideThemeOwnerで対象を求める。
 */
export function setTheme(deck: Deck, theme: Theme, masterId?: string): Operation[] {
  if (masterId === undefined) return [{ type: "setDeckProps", props: { theme } }];
  const masters = deck.masters ?? [];
  const index = masters.findIndex((m) => m.id === masterId);
  if (index < 0) throw new OperationError("not-found", `Master not found: ${masterId}`);
  return [{ type: "setDeckProps", props: { masters: masters.map((m, i) => (i === index ? { ...m, theme } : m)) } }];
}

/** The master whose theme a slide, a layout or a master uses. Undefined when that is the document's theme. */
export function slideThemeOwner(deck: Deck, surface: Surface): string | undefined {
  const master = surfaceMaster(deck, surface);
  return master?.theme ? master.id : undefined;
}

export interface ThemePaletteEntry {
  /** 指定に使う参照。濃淡は PowerPoint と同じく lumMod・lumOff で表す。 */
  color: Color;
  /** テーマで解決した RGB（大文字16進6桁）。 */
  rgb: string;
  /** 濃淡の説明（例: 明るく80%・暗く25%）。基本色では空。 */
  tone: string;
}

const PALETTE_BASES = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"] as const;

/**
 * PowerPoint のテーマ色の一覧と同じ並び（基本10色 × 基本色と5段階の濃淡）と、リンクの2色。
 * 白は暗く、黒は明るく、その他は明るく80/60/40%・暗く25/50%にする。編集画面の色選択と LLM の読み取りで共通に使う。
 */
export function themePalette(theme: Theme): { name: ThemeColorName; base: ThemePaletteEntry; variants: ThemePaletteEntry[] }[] {
  const entry = (color: Color, tone: string): ThemePaletteEntry => ({ color, rgb: resolveColor(color, theme), tone });
  const tone = (amount: number) => (amount > 0 ? `明るく${amount / 1000}%` : `暗く${-amount / 1000}%`);
  return [...PALETTE_BASES, "hlink" as const, "folHlink" as const].map((name) => {
    const base: Color = { kind: "theme", value: name };
    const rgb = resolveColor(base, theme);
    const amounts = (PALETTE_BASES as readonly string[]).includes(name)
      ? rgb === "FFFFFF"
        ? [-5000, -15000, -25000, -35000, -50000]
        : rgb === "000000"
          ? [50000, 35000, 25000, 15000, 5000]
          : [80000, 60000, 40000, -25000, -50000]
      : [];
    return {
      name,
      base: entry(base, ""),
      variants: amounts.map((amount) =>
        entry(
          {
            ...base,
            transforms:
              amount > 0
                ? [
                    { kind: "lumMod", value: 100000 - amount },
                    { kind: "lumOff", value: amount },
                  ]
                : [{ kind: "lumMod", value: 100000 + amount }],
          },
          tone(amount),
        ),
      ),
    };
  });
}

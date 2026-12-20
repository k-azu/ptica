import { OperationError } from "@ptica/core/app-api";
import type { CustomRenderContext } from "@ptica/renderer";

type FontTheme = Pick<NonNullable<CustomRenderContext["theme"]>, "fonts">;
const isObject = (v: unknown): v is Record<string, unknown> => Boolean(v) && typeof v === "object" && !Array.isArray(v);

/** 枠内へ図を置く位置と拡大率。単位は枠と図の寸法と同じ。 */
interface FitPlacement {
  scale: number;
  x: number;
  y: number;
}

/**
 * 描画後の図全体（軸・凡例・タイトルを含む）を、縦横比を保って枠内へ中央配置する。
 * 余る方向の余白は両側へ均等に分ける。
 */
export function fitPlacement(frameWidth: number, frameHeight: number, width: number, height: number): FitPlacement {
  if (!(frameWidth > 0 && frameHeight > 0 && width > 0 && height > 0))
    throw new OperationError("render-failed", "Cannot measure chart dimensions.");
  const scale = Math.min(frameWidth / width, frameHeight / height);
  return { scale, x: (frameWidth - width * scale) / 2, y: (frameHeight - height * scale) / 2 };
}

/** Vegaが出力したSVG文字列から、図全体の幅と高さを読む。 */
export function svgSize(svg: string): { width: number; height: number } {
  const tag = /<svg\b[^>]*>/.exec(svg)?.[0] ?? "";
  const read = (name: string) => Number(new RegExp(`\\s${name}="([\\d.]+)"`).exec(tag)?.[1]);
  const width = read("width"),
    height = read("height");
  if (!(width > 0 && height > 0)) throw new OperationError("render-failed", "Cannot measure chart dimensions.");
  return { width, height };
}

const COMPOSITE_KEYS = ["hconcat", "vconcat", "concat", "facet", "repeat"];
/** layoutを持つ図（複合図）になり得る形か。単一ビュー・layerは常にfitで描く。 */
export function mayBeComposite(spec: Record<string, unknown>): boolean {
  if (COMPOSITE_KEYS.some((key) => key in spec)) return true;
  const encoding = spec.encoding;
  return isObject(encoding) && ("row" in encoding || "column" in encoding || "facet" in encoding);
}
/** 仕様とテーマが使うフォント名。読み込み前に測った寸法で配置しないよう、描く前に読み込む。 */
export function usedFonts(spec: unknown, theme: FontTheme | undefined): string[] {
  const names = new Set<string>(theme ? [theme.fonts.minor.latin, theme.fonts.major.latin] : []);
  const visit = (value: unknown) => {
    if (Array.isArray(value)) for (const item of value) visit(item);
    else if (isObject(value))
      for (const [key, item] of Object.entries(value)) {
        if (typeof item === "string" && /^(font|[a-z]+Font)$/.test(key)) names.add(item);
        else visit(item);
      }
  };
  visit(spec);
  return [...names].filter(Boolean);
}

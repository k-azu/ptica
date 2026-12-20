import { type FontCatalog, type FontCatalogEntry, OperationError, standardFontCatalog } from "@ptica/core/app-api";
import { findCatalogFont, fontFamilyNames } from "@ptica/core/engine";
export interface FontChoice {
  family: string;
  /** 対応フォントの一覧にあるか。一覧に無い文書の現在値は false。 */
  supported: boolean;
  group: string;
  /** この描画環境で読み込めるか。unavailable は未インストールとは限らない（名前の違いや許可の制限でも起こる）。 */
  status: "available" | "unavailable" | "unknown";
}
type FontWindow = Window & {
  FontFace?: typeof FontFace;
  queryLocalFonts?: () => Promise<{ family: string; fullName: string; postscriptName: string }[]>;
};
// 描画端末での確認結果は、同じDocumentのどの選択欄でも同じなので使い回す。
const probes = new WeakMap<Document, Map<string, Promise<FontChoice["status"]>>>();
const quoted = (text: string) =>
  `"${text
    .replace(/\\/gu, "\\\\")
    .replace(/"/gu, '\\"')
    .replace(/[\r\n\f]/gu, " ")}"`;

function groupOf(entry: FontCatalogEntry | undefined): string {
  if (!entry) return "一覧外";
  const { bundled } = entry;
  if (bundled.includes("office")) return "Office";
  if (bundled.includes("windows") && bundled.includes("macos")) return "Windows / macOS";
  if (bundled.includes("windows")) return "Windows";
  if (bundled.includes("macos")) return "macOS";
  return "追加フォント";
}

/** 選択欄ごとの候補。 */
export interface FontChoiceOptions {
  /** 省略時はstandardFontCatalog。端末のフォントを候補にするときは、ホストが extendFontCatalog で足した一覧を渡す。 */
  catalog?: FontCatalog;
}

/**
 * 対応フォントの一覧と文書の現在値について、描画するブラウザで読み込めるかを確認する。文書を変えず、フォントの外部取得はしない。
 * 一覧に無い現在値は、名前を保ったまま supported:false で返す。
 */
export async function getFontChoices(
  doc: Document,
  currentFamilies: readonly string[] = [],
  options: FontChoiceOptions = {},
): Promise<FontChoice[]> {
  const win = doc.defaultView as FontWindow | null,
    catalog = options.catalog ?? standardFontCatalog;
  let cache = probes.get(doc);
  if (!cache) {
    cache = new Map();
    probes.set(doc, cache);
  }
  const items = new Map<string, { entry?: FontCatalogEntry; names: string[] }>();
  const add = (family: string, entry: FontCatalogEntry | undefined) => {
    if (family.trim() && !items.has(family))
      items.set(family, { ...(entry ? { entry } : {}), names: [...new Set([...fontFamilyNames(family), ...(entry?.aliases ?? [])])] });
  };
  for (const entry of catalog) add(entry.family, entry);
  // 現在値は書き換えないので、一覧の別名（Yu Gothic など）でもその名前のまま選べるようにする。
  for (const family of currentFamilies) add(family, findCatalogFont(catalog, family));
  const loaded = new Set<string>();
  doc.fonts?.forEach((font) => {
    if (font.status === "loaded") loaded.add(font.family.replace(/^(["'])(.*)\1$/u, "$2"));
  });
  return Promise.all(
    [...items].map(async ([family, { entry, names }]): Promise<FontChoice> => {
      const base = { family, supported: !!entry, group: groupOf(entry) };
      if (names.some((name) => loaded.has(name))) return { ...base, status: "available" };
      const key = names.join("\n");
      let probe = cache.get(key);
      if (!probe) {
        probe = (async (): Promise<FontChoice["status"]> => {
          if (!win?.FontFace) return "unknown";
          try {
            // check()は未インストールでもtrueになる。local()の読み込み成否で代替フォントへの置換を区別する。
            const face = new win.FontFace("ptica-font-probe", names.map((name) => `local(${quoted(name)})`).join(","));
            await face.load();
            return "available";
          } catch {
            return "unavailable";
          }
        })();
        cache.set(key, probe);
      }
      return { ...base, status: await probe };
    }),
  );
}

/**
 * Gets the local fonts from the browser and returns each family with its other names (full and PostScript names).
 * The result can be passed to extendFontCatalog. It works only in browsers with the Local Font Access API, such as
 * Chrome and Edge, and the browser asks for permission when it is called from a user action such as a click. The
 * editor UI never calls it itself.
 */
export async function queryLocalFontFamilies(win: Window): Promise<{ family: string; aliases: string[] }[]> {
  const query = (win as FontWindow).queryLocalFonts;
  if (typeof query !== "function")
    throw new OperationError("unsupported-environment", "This browser cannot list local fonts: the Local Font Access API is unavailable.");
  const families = new Map<string, Set<string>>();
  for (const font of await query.call(win)) {
    const family = font.family.trim();
    if (!family) continue;
    const aliases = families.get(family) ?? new Set<string>();
    for (const name of [font.fullName, font.postscriptName]) if (name?.trim() && name.trim() !== family) aliases.add(name.trim());
    families.set(family, aliases);
  }
  return [...families].map(([family, aliases]) => ({ family, aliases: [...aliases] }));
}

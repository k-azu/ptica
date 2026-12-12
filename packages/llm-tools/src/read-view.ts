// LLM が文書の全体をつかむための、要約した読み取りビュー。細部は read_deck に slideId を渡して読む。

import type { ExtensionRegistry, JsonValue } from "@ptica/core/app-api";
import { type Deck, extractText, type SlideElement, type Theme, textLength, themePalette } from "@ptica/core/app-api";
import { slideThemeOwner } from "@ptica/core/engine";
import { pt } from "./read-points.ts";

const TEXT_PREVIEW = 200;

export interface ElementSummary {
  id: string;
  type: SlideElement["type"];
  name: string;
  role: SlideElement["role"];
  /** 位置と寸法（pt）と回転（度）。 */
  rect: { x: number; y: number; width: number; height: number; rotation?: number };
  /** テキストの冒頭（段落は改行で区切る）。 */
  text?: string;
  /** 独自要素の本文領域ごとの冒頭。文字操作のtextSlotとして指定できる。 */
  textSlots?: Record<string, string>;
  pageNumber?: { visible: boolean };
  placeholder?: SlideElement["placeholder"];
  children?: ElementSummary[];
  custom?: { extension: string; dataVersion: number; summary?: JsonValue };
  table?: { rows: number; columns: number; cells: number };
}

export interface DeckOutline {
  metadata?: Deck["metadata"];
  version: number;
  /** pt。 */
  slideSize: { width: number; height: number };
  pageNumbering?: Deck["pageNumbering"];
  headerFooter?: Deck["headerFooter"];
  defaultMasterLayoutId?: string;
  sections?: Deck["sections"];
  fonts: Deck["theme"]["fonts"];
  assets: Pick<Deck["assets"][number], "id" | "mimeType" | "pixelWidth" | "pixelHeight">[];
  designs?: { masters: { id: string; name: string; theme: Deck["theme"] }[]; layouts: { id: string; name: string; masterId: string }[] };
  /**
   * 使われているテーマ。id は "document"（文書の既定）か、独自のテーマを持つマスターのID。
   * colors は配色の RGB、palette（includePalette のとき）は編集画面と同じ濃淡の一覧で、color をそのまま色の指定に使える。
   */
  themes: ThemeSummary[];
  slides: { masterLayoutId?: string; hidden?: boolean; id: string; index: number; theme: string; elements: ElementSummary[] }[];
}

export interface ThemeSummary {
  id: string;
  name: string;
  colors: Theme["colors"];
  fonts: Theme["fonts"];
  palette?: { name: string; rgb: string; variants: { tone: string; rgb: string; color: unknown }[] }[];
}

export function outline(deck: Deck, version: number, options: { palette?: boolean; extensions?: ExtensionRegistry } = {}): DeckOutline {
  const theme = (id: string, name: string, value: Theme) => themeSummary(id, name, value, options.palette);
  return outlineWith(deck, version, theme, (slide) => ({ elements: slide.elements.map((el) => summarize(el, options.extensions)) }));
}

/** スライドに効いているテーマ（独自のテーマを持つマスター、なければ文書）の概要。 */
export function slideThemeSummary(deck: Deck, slide: Deck["slides"][number], palette = false): ThemeSummary {
  const owner = slideThemeOwner(deck, slide);
  const master = owner ? deck.masters!.find((m) => m.id === owner)! : undefined;
  return themeSummary(
    owner ?? "document",
    master ? `${master.name}（${master.theme!.name}）` : deck.theme.name,
    master?.theme ?? deck.theme,
    palette,
  );
}

function themeSummary(id: string, name: string, value: Theme, palette = false): ThemeSummary {
  return {
    id,
    name,
    colors: value.colors,
    fonts: value.fonts,
    ...(palette
      ? {
          palette: themePalette(value).map((entry) => ({
            name: entry.name,
            rgb: entry.base.rgb,
            variants: entry.variants.map(({ tone, rgb, color }) => ({ tone, rgb, color })),
          })),
        }
      : {}),
  };
}

/** 初回は各ページの先頭の文言だけを返す。独自要素の詳細取得や全要素の走査は編集対象を選んでから行う。 */
export function overview(deck: Deck, version: number, palette = false) {
  return outlineWith(
    deck,
    version,
    (id, name, value) => themeSummary(id, name, value, palette),
    (slide) => {
      const title =
        slide.elements.find((el) => el.role === "title" && el.type === "shape" && el.text) ??
        slide.elements.find((el) => el.type === "shape" && el.text);
      let preview = "";
      if (title?.type === "shape" && title.text) {
        for (const paragraph of title.text.paragraphs) {
          for (const run of paragraph.inlines) {
            preview += (run.type === "text" ? run.text : " ").slice(0, TEXT_PREVIEW - preview.length);
            if (preview.length >= TEXT_PREVIEW) break;
          }
          if (preview.trim()) break;
        }
      }
      return { elementCount: slide.elements.length, title: preview.trim() };
    },
  );
}
function outlineWith<T extends object>(
  deck: Deck,
  version: number,
  theme: (id: string, name: string, value: Theme) => ThemeSummary,
  summary: (slide: Deck["slides"][number]) => T,
) {
  return {
    version,
    ...(deck.metadata !== undefined ? { metadata: deck.metadata } : {}),
    ...(deck.defaultMasterLayoutId ? { defaultMasterLayoutId: deck.defaultMasterLayoutId } : {}),
    ...(deck.sections ? { sections: deck.sections } : {}),
    ...(deck.pageNumbering ? { pageNumbering: deck.pageNumbering } : {}),
    ...(deck.headerFooter ? { headerFooter: deck.headerFooter } : {}),
    ...(deck.masters
      ? {
          designs: {
            masters: deck.masters.map(({ id, name, theme }) => ({ id, name, theme: theme ?? deck.theme })),
            layouts: (deck.masterLayouts ?? []).map(({ id, name, masterId }) => ({ id, name, masterId })),
          },
        }
      : {}),
    slideSize: { width: pt(deck.slideSize.cx), height: pt(deck.slideSize.cy) },
    fonts: deck.theme.fonts,
    themes: [
      theme("document", deck.theme.name, deck.theme),
      ...(deck.masters ?? []).flatMap((m) => (m.theme ? [theme(m.id, `${m.name}（${m.theme.name}）`, m.theme)] : [])),
    ],
    assets: deck.assets.map(({ id, mimeType, pixelWidth, pixelHeight }) => ({ id, mimeType, pixelWidth, pixelHeight })),
    slides: deck.slides.map((s, index) => ({
      id: s.id,
      ...(s.masterLayoutId ? { masterLayoutId: s.masterLayoutId } : {}),
      ...(s.hidden ? { hidden: true } : {}),
      index,
      theme: slideThemeOwner(deck, s) ?? "document",
      ...summary(s),
    })),
  };
}

function summarize(el: SlideElement, extensions?: ExtensionRegistry): ElementSummary {
  const { x, y, cx, cy, rot } = el.frame;
  const rect = { x: pt(x), y: pt(y), width: pt(cx), height: pt(cy), ...(rot ? { rotation: rot / 60000 } : {}) };
  const out: ElementSummary = { id: el.id, type: el.type, name: el.name, role: el.role, rect };
  if (el.placeholder) out.placeholder = el.placeholder;
  if (el.type === "shape" && el.pageNumber) out.pageNumber = el.pageNumber;
  if (el.type === "shape" && el.text) {
    const text = extractText(el.text, 0, textLength(el.text))
      .map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))
      .join("\n");
    out.text = text.length > TEXT_PREVIEW ? `${text.slice(0, TEXT_PREVIEW)}…` : text;
  }
  if (el.type === "table") {
    out.table = { rows: el.rows.map((r) => r.height).length, columns: el.columns.map((c) => c.width).length, cells: el.cells.length };
    out.text = el.cells
      .map((c) => c.text.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n"))
      .join(" | ")
      .slice(0, TEXT_PREVIEW);
  }
  if (el.type === "custom") {
    const summary = extensions?.summarize(el);
    out.custom = { extension: el.extension, dataVersion: el.dataVersion, ...(summary !== undefined ? { summary } : {}) };
  }
  if (el.type === "custom" && el.textSlots)
    out.textSlots = Object.fromEntries(
      Object.entries(el.textSlots).map(([name, body]) => [
        name,
        body.paragraphs
          .map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))
          .join("\n")
          .slice(0, TEXT_PREVIEW),
      ]),
    );
  if (el.type === "group") out.children = el.children.map((el) => summarize(el, extensions));
  return out;
}

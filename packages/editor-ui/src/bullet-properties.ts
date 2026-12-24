// The marks and the indents of paragraphs.
import type { FontChoiceOptions } from "@ptica/canvas";
import {
  applyColorEdit,
  type Bullet,
  type ImageAsset,
  type Paragraph,
  points,
  sameJson,
  type TextFormat,
  type TextStyle,
  type TextStylePatch,
  type Theme,
} from "@ptica/core/engine";
import { colorEdit } from "./color-field.ts";
import { glyph, iconButton, type SegmentItem } from "./icon-controls.ts";
import { PropertyFields } from "./property-fields.ts";

export type ParagraphProps = Partial<Omit<Paragraph, "inlines" | "endStyle">>;

/** The paragraphs that the fields are for. */
interface ParagraphTarget {
  /** The format as it is at that moment, which can be newer than the one the fields show. */
  format(): Pick<TextFormat, "style" | "paragraph"> | null;
  readonly mixed: ReadonlySet<string>;
  readonly theme: Theme;
  readonly fonts?: FontChoiceOptions | undefined;
  apply(style: TextStylePatch, paragraph: ParagraphProps): void;
}
export interface BulletOptions {
  readonly images?: readonly ImageAsset[];
  importImage?(): void;
  changeLevel?(direction: -1 | 1): void;
}

const KINDS = { none: undefined, char: "記号", number: "番号", image: "画像の記号" } as const;
/** What a closed section says of a bullet, or undefined for none. */
export const bulletSummary = (bullet: Bullet): string | undefined => KINDS[bullet.kind];

const DEFAULTS = {
  none: { kind: "none" },
  char: { kind: "char", char: "•", size: 100000, font: { kind: "name", value: "Arial" } },
  number: { kind: "number", scheme: "arabicPeriod", startAt: 1 },
} as const satisfies Record<string, Bullet>;
export const newBullet = (kind: keyof typeof DEFAULTS): Bullet => ({ ...DEFAULTS[kind] });
/** The icons of the kinds of bullets, for the panel and the bubble. */
export const bulletKinds = (doc: Document) =>
  ({
    none: { icon: () => glyph(doc, "なし", { fontSize: "12px" }), label: "箇条書きなし" },
    char: { icon: "bullets", label: "記号の箇条書き" },
    number: { icon: () => glyph(doc, "1.", { fontSize: "12px", fontWeight: "600" }), label: "番号の箇条書き" },
  }) as const;

const fontNameOf = (font: Extract<Bullet, { kind: "char" }>["font"], theme: Theme): string =>
  font ? (font.kind === "name" ? font.value : theme.fonts[font.value].latin) : "";

/** The kind and the level of the bullets, what they are, and in a fold how they look. */
export function bulletFields(parent: HTMLElement, target: ParagraphTarget, options: BulletOptions = {}): void {
  const drawn = target.format();
  if (!drawn) return;
  const { theme, mixed } = target;
  const { images = [], importImage, changeLevel } = options;
  const { paragraph } = drawn;
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent, undefined, target.fonts);
  const b = paragraph.bullet;
  const isWingdingsCircle = (bullet: Bullet) =>
    bullet.kind === "char" && fontNameOf(bullet.font, theme).toLowerCase() === "wingdings" && ["\uf06c", "l"].includes(bullet.char);
  const wingdingsCircle = isWingdingsCircle(b);

  const kinds: Partial<Record<Bullet["kind"], SegmentItem>> = {
    ...bulletKinds(doc),
    ...(images.length && { image: { icon: "image", label: "画像の箇条書き" } }),
  };
  const row = fields.row("箇条書き", () => {
    fields.segments<string>("bullet", "箇条書き", kinds as Record<string, SegmentItem>, mixed.has("bullet") ? undefined : b.kind);
    if (changeLevel)
      for (const [direction, label, icon] of [
        [-1, "箇条書きの階層を上げる", "outdent"],
        [1, "箇条書きの階層を下げる", "indent"],
      ] as const)
        fields.append(iconButton(doc, label, icon, () => changeLevel(direction)));
  });
  row.classList.add("pg-row-tight");
  if (b.kind === "char")
    fields.select(
      "symbol",
      "記号の候補",
      [
        ["•", "• 小さい黒丸"],
        ["●", "● 大きい黒丸"],
        ["○", "○"],
        ["■", "■"],
        ["◆", "◆"],
        ["✓", "✓"],
        ["→", "→"],
      ],
      wingdingsCircle ? "●" : b.char,
      { caption: "記号", unlisted: `${b.char} 独自の記号` },
    );
  if (b.kind === "number")
    fields.select(
      "scheme",
      "番号形式",
      [
        ["arabicPeriod", "1. 2. 3."],
        ["arabicParenR", "1) 2) 3)"],
        ["romanUcPeriod", "I. II. III."],
        ["romanLcPeriod", "i. ii. iii."],
        ["alphaUcPeriod", "A. B. C."],
        ["alphaLcPeriod", "a. b. c."],
        ["circleNumDbPlain", "① ② ③"],
      ],
      b.scheme,
    );
  if (b.kind === "image")
    fields.select(
      "asset",
      "箇条書きの画像",
      images.map((a) => [a.id, a.uri.startsWith("asset:") ? a.id : a.uri]),
      b.assetId,
      { caption: "画像" },
    );
  if (b.kind !== "none" || importImage) fields.details("記号の詳細", "bulletDetails");
  if (b.kind === "char") {
    const char = fields.input("char", "独自の記号", wingdingsCircle ? "●" : b.char);
    char.required = true;
    char.addEventListener("input", () => char.setCustomValidity([...char.value].length > 2 ? "記号は2文字以内にしてください" : ""));
  }
  if (b.kind === "number") {
    fields.select(
      "restart",
      "番号の継続",
      [
        ["false", "前の番号から続ける"],
        ["true", "この段落から振り直す"],
      ],
      String(b.restart ?? false),
    );
    fields.number("startAt", "開始番号", b.startAt, { min: 1, max: 32767, whole: true });
  }
  if (b.kind !== "none") {
    const fixed = b.sizePoints !== undefined;
    const percent = { unit: "percent", min: 25, max: 400 } as const,
      point = { unit: "textPt", min: 1, max: 4000 } as const;
    fields.number("bulletSize", "記号・番号の大きさ", b.sizePoints ?? b.size ?? 100000, {
      ...(fixed ? point : percent),
      or: fixed ? percent : point,
      caption: "大きさ",
    });
  }
  if (b.kind === "char" || b.kind === "number") {
    fields.select(
      "colorMode",
      "記号・番号の色",
      [
        ["text", "本文と同じ"],
        ["custom", "色を指定"],
      ],
      b.color ? "custom" : "text",
      { caption: "色" },
    );
    if (b.color) fields.color("bulletColor", "記号・番号の指定色", b.color, theme, { caption: "指定色" });
    fields.select(
      "fontMode",
      "記号・番号のフォント",
      [
        ["text", "本文と同じ"],
        ["custom", "フォントを指定"],
      ],
      b.font ? "custom" : "text",
      { caption: "フォント" },
    );
    if (b.font) fields.font("bulletFont", "記号・番号の指定フォント", fontNameOf(b.font, theme), { caption: "指定フォント" });
  }
  if (importImage) fields.button("画像を箇条書きに使う…", importImage);

  fields.onChange((event) => {
    const own = target.format();
    if (!own) return;
    const bullet = changedBullet(own.paragraph.bullet, own.style, event);
    if (!sameJson(bullet, own.paragraph.bullet)) target.apply({}, { bullet });
    fields.dirty.clear();
  });

  const changedBullet = (b: Bullet, style: TextStyle, event: Event): Bullet => {
    const { dirty } = fields;
    const wingdingsCircle = isWingdingsCircle(b);
    const presetFont = wingdingsCircle || (b.kind === "char" && b.char === "•" && fontNameOf(b.font, theme).toLowerCase() === "arial");
    let bullet: Bullet = { ...b };
    if (dirty.has("bullet")) {
      const kind = fields.value("bullet") as Bullet["kind"];
      bullet = kind === "image" ? { kind, assetId: images[0]!.id, size: 100000 } : newBullet(kind);
    }
    if (bullet.kind === "char") {
      if (dirty.has("symbol")) {
        bullet.char = fields.value("symbol");
        if (bullet.char === "●") {
          bullet.char = "l";
          bullet.font = { kind: "name", value: "Wingdings" };
        } else if (bullet.char === "•") bullet.font = { kind: "name", value: "Arial" };
        else if (presetFont) delete bullet.font;
      }
      if (dirty.has("char")) {
        bullet.char = fields.value("char");
        if (presetFont) delete bullet.font;
      }
    }
    if (bullet.kind === "number") {
      if (dirty.has("scheme")) bullet.scheme = fields.value("scheme") as typeof bullet.scheme;
      if (dirty.has("restart")) bullet.restart = fields.value("restart") === "true";
      if (dirty.has("startAt")) {
        bullet.startAt = fields.stored("startAt");
        bullet.restart = true;
      }
    }
    if (bullet.kind === "image" && dirty.has("asset")) bullet.assetId = fields.value("asset");
    if (bullet.kind !== "none" && dirty.has("bulletSize")) {
      const { stored, unit } = fields.typed("bulletSize")!;
      if (unit === "percent") {
        bullet.size = stored;
        delete bullet.sizePoints;
      } else bullet.sizePoints = stored;
    }
    if (bullet.kind === "char" || bullet.kind === "number") {
      if (dirty.has("colorMode")) {
        if (fields.value("colorMode") === "text") delete bullet.color;
        else bullet.color ??= style.color;
      }
      const input = fields.fields.get("bulletColor") as HTMLInputElement | undefined;
      const edit = input && colorEdit(event, input);
      if (edit && edit.kind !== "none") bullet.color = applyColorEdit(bullet.color ?? style.color, edit);
      if (dirty.has("fontMode")) {
        if (fields.value("fontMode") === "text") delete bullet.font;
        else bullet.font ??= style.fonts.latin;
      }
      if (dirty.has("bulletFont")) bullet.font = { kind: "name", value: fields.value("bulletFont") };
      // A code of a symbol font would show as another character in a text font.
      if (
        wingdingsCircle &&
        bullet.kind === "char" &&
        (dirty.has("fontMode") || dirty.has("bulletFont")) &&
        fontNameOf(bullet.font, theme).toLowerCase() !== "wingdings"
      )
        bullet.char = "●";
    }
    return bullet;
  };
}

const MAX_INDENT = 4032;
const MAX_TABS = 32;

/** Where the lines of a paragraph start, and where the Tab key goes. */
export function indentFields(parent: HTMLElement, target: ParagraphTarget): void {
  const paragraph = target.format()?.paragraph;
  if (!paragraph) return;
  const own = () => target.format()?.paragraph;
  const fields = new PropertyFields(parent);
  fields.details("字下げと Tab", "paragraphDetails");
  fields.number("marginLeft", "本文位置(pt)", paragraph.marginLeft, {
    unit: "pt",
    min: 0,
    max: MAX_INDENT,
    caption: "本文の位置",
    mixed: target.mixed.has("marginLeft"),
  });
  fields.number("marker", "記号・1行目の位置(pt)", paragraph.marginLeft + paragraph.indent, {
    unit: "pt",
    min: -12096,
    max: 16128,
    caption: "1行目の位置",
    mixed: target.mixed.has("marker"),
  });
  fields.number("step", "既定のタブ間隔(pt)", paragraph.defaultTabSize ?? points(36), {
    unit: "pt",
    min: 0.1,
    max: MAX_INDENT,
    caption: "Tab の幅",
  });
  for (const [i, tab] of (paragraph.tabs ?? []).entries())
    fields.row(`止まる位置 ${i + 1}`, () => {
      fields.number(`pos${i}`, `タブ${i + 1}の位置(pt)`, tab.position, { unit: "pt", min: 0, max: MAX_INDENT });
      fields.select(
        `align${i}`,
        `タブ${i + 1}の揃え`,
        [
          ["left", "左"],
          ["center", "中央"],
          ["right", "右"],
          ["decimal", "小数点"],
        ],
        tab.align,
      );
      fields.append(
        iconButton(parent.ownerDocument, `タブ${i + 1}を削除`, "trash", () => {
          const tabs = own()?.tabs;
          if (tabs?.[i]) target.apply({}, { tabs: tabs.filter((_, index) => index !== i) });
        }),
      );
    });
  fields.link("止まる位置を足す", () => {
    const now = own();
    if (!now || (now.tabs?.length ?? 0) >= MAX_TABS) return;
    const last = Math.max(0, ...(now.tabs ?? []).map((tab) => tab.position));
    const position = Math.min(points(MAX_INDENT), last + (now.defaultTabSize ?? points(36)));
    target.apply({}, { tabs: [...(now.tabs ?? []), { position, align: "left" }] });
  });
  fields.onChange(() => {
    const now = own();
    if (!now) return;
    const { dirty } = fields;
    const props: ParagraphProps = {};
    if (dirty.has("marginLeft") || dirty.has("marker")) {
      // The indent is the place of the marker from the text, and moving one of them leaves the other where it is.
      const marginLeft = dirty.has("marginLeft") ? fields.stored("marginLeft") : now.marginLeft;
      if (dirty.has("marginLeft")) props.marginLeft = marginLeft;
      props.indent = (dirty.has("marker") ? fields.stored("marker") : now.marginLeft + now.indent) - marginLeft;
    }
    if (dirty.has("step")) props.defaultTabSize = fields.stored("step");
    const changed = (now.tabs ?? []).map((tab, i) => ({
      position: dirty.has(`pos${i}`) ? fields.stored(`pos${i}`) : tab.position,
      align: dirty.has(`align${i}`) ? (fields.value(`align${i}`) as typeof tab.align) : tab.align,
    }));
    if (!sameJson(changed, now.tabs ?? [])) props.tabs = changed.sort((a, b) => a.position - b.position);
    if (Object.keys(props).length) target.apply({}, props);
    dirty.clear();
  });
}

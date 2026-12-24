import type { FontChoiceOptions } from "@ptica/canvas";
import {
  type Bullet,
  EMU_PER_POINT,
  type ImageAsset,
  type Paragraph,
  points,
  resolveColor,
  sameJson,
  type TextStyle,
  type Theme,
} from "@ptica/core/engine";
import { colorValue } from "./color-picker.ts";
import { glyph, iconSegments, propertyIcon } from "./icon-controls.ts";
import { detailsBlock, PropertyFields } from "./property-fields.ts";
import { SPACING_UNITS } from "./units.ts";

export type ParagraphProps = Partial<Omit<Paragraph, "inlines" | "endStyle">>;

const fontNameOf = (font: Extract<Bullet, { kind: "char" }>["font"], theme: Theme): string =>
  font ? (font.kind === "name" ? font.value : theme.fonts[font.value].latin) : "";

/**
 * 箇条書きと段落配置は文字の書式とは独立して変更する。普段使う種類・記号・階層だけを見せ、
 * 記号のサイズ・色・フォントと、段落の間隔・インデント・タブは同じ節の詳細に入れる。
 */
export function bulletProperties(
  parent: HTMLElement,
  /** The format of the text as it is at that moment, which can be newer than the one the fields show. */
  format: () => { paragraph: Paragraph; style: TextStyle } | null,
  theme: Theme,
  apply: (props: ParagraphProps) => void,
  images: readonly ImageAsset[] = [],
  importImage?: () => void,
  changeLevel?: (direction: -1 | 1) => void,
  fonts: FontChoiceOptions = {},
): void {
  const drawn = format();
  if (!drawn) return;
  const { paragraph: p, style } = drawn;
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent, "箇条書き", fonts);
  const b = p.bullet;
  const isWingdingsCircle = (bullet: Bullet) =>
    bullet.kind === "char" && fontNameOf(bullet.font, theme).toLowerCase() === "wingdings" && ["\uf06c", "l"].includes(bullet.char);
  const wingdingsCircle = isWingdingsCircle(b);
  const numeric = (key: string, label: string, value: number, min: number, max: number, step = "any", owner = fields) => {
    const field = owner.input(key, label, value, "number");
    field.min = String(min);
    field.max = String(max);
    field.step = step;
    field.required = true;
    return field;
  };
  fields.select(
    "bullet",
    "箇条書き",
    [["none", "なし"], ["char", "記号"], ["number", "番号"], ...(images.length ? ([["image", "画像"]] as const) : [])],
    b.kind,
  );
  const row = doc.createElement("div");
  row.className = "pg-icon-row";
  const kindLabel = fields.fields.get("bullet")!.closest("label")!;
  row.append(
    iconSegments(fields.fields.get("bullet") as HTMLSelectElement, {
      none: { icon: () => glyph(doc, "なし", { fontSize: "12px" }), label: "箇条書きなし" },
      char: { icon: () => glyph(doc, "•", { fontSize: "20px" }), label: "記号の箇条書き" },
      number: { icon: () => glyph(doc, "1.", { fontSize: "12px", fontWeight: "600" }), label: "番号の箇条書き" },
      image: { icon: "image", label: "画像の箇条書き" },
    }),
  );
  kindLabel.remove();
  if (changeLevel)
    for (const [direction, label, icon] of [
      [-1, "箇条書きの階層を上げる", "outdent"],
      [1, "箇条書きの階層を下げる", "indent"],
    ] as const) {
      const button = doc.createElement("button");
      button.type = "button";
      button.className = "pg-icon-action";
      button.setAttribute("aria-label", label);
      button.title = label;
      button.append(propertyIcon(doc, icon));
      button.addEventListener("click", () => changeLevel(direction));
      row.append(button);
    }
  fields.parent.append(row);
  // 種類ごとの主な選択肢（記号・番号形式・画像）は常に見せる。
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
        ["custom", "独自の記号"],
      ],
      wingdingsCircle ? "●" : ["•", "○", "■", "◆", "✓", "→"].includes(b.char) ? b.char : "custom",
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
    );
  fields.details("記号の詳細", "bulletDetails");
  if (b.kind === "char") {
    const char = fields.input("char", "独自の記号", wingdingsCircle ? "●" : b.char);
    char.required = true;
    char.addEventListener("input", () => char.setCustomValidity(""));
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
    numeric("startAt", "開始番号", b.startAt, 1, 32767, "1");
  }
  if (b.kind !== "none") {
    fields.select(
      "sizeKind",
      "記号・番号のサイズ単位",
      [
        ["percent", "本文に対する割合 (%)"],
        ["points", "固定サイズ (pt)"],
      ],
      b.sizePoints ? "points" : "percent",
    );
    numeric(
      "bulletSize",
      "記号・番号のサイズ",
      b.sizePoints ? b.sizePoints / 100 : (b.size ?? 100000) / 1000,
      b.sizePoints ? 1 : 25,
      b.sizePoints ? 4000 : 400,
    );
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
    );
    fields.input("bulletColor", "記号・番号の指定色", `#${resolveColor(b.color ?? style.color, theme)}`, "color");
    fields.select(
      "fontMode",
      "記号・番号のフォント",
      [
        ["text", "本文と同じ"],
        ["custom", "フォントを指定"],
      ],
      b.font ? "custom" : "text",
    );
    const font = b.font ?? style.fonts.latin;
    fields.font("bulletFont", "記号・番号の指定フォント", font.kind === "name" ? font.value : theme.fonts[font.value].latin);
  }
  if (importImage) fields.button("画像を箇条書きに使う…", importImage);
  // 段落の間隔・インデント・タブは、同じ節の別の詳細にまとめる（記号と本文の位置は箇条書きと一緒に調整するため）。
  const paragraphs = new PropertyFields(detailsBlock(fields.parent, "段落の間隔・インデント・タブ", "paragraphDetails"));
  numeric("marginLeft", "本文位置 (pt)", p.marginLeft / EMU_PER_POINT, 0, 4032, "any", paragraphs);
  numeric("marker", "記号・1行目の位置 (pt)", (p.marginLeft + p.indent) / EMU_PER_POINT, -12096, 16128, "any", paragraphs);
  for (const [key, label] of [
    ["spaceBefore", "段落前"],
    ["spaceAfter", "段落後"],
  ] as const) {
    paragraphs.select(
      `${key}Kind`,
      `${label}の単位`,
      [
        ["points", "pt"],
        ["percent", "%"],
      ],
      p[key].kind,
    );
    numeric(
      key,
      `${label}の間隔`,
      p[key].value / (p[key].kind === "points" ? 100 : 1000),
      0,
      p[key].kind === "points" ? 1584 : 13200,
      "any",
      paragraphs,
    );
  }
  fields.onChange(() => {
    const own = format();
    if (!own) return;
    const { style } = own;
    const b = own.paragraph.bullet;
    const wingdingsCircle = isWingdingsCircle(b);
    const presetFont = wingdingsCircle || (b.kind === "char" && b.char === "•" && fontNameOf(b.font, theme).toLowerCase() === "arial");
    const dirty = fields.dirty;
    let bullet: Bullet = { ...b };
    if (dirty.has("bullet")) {
      const kind = fields.value("bullet");
      bullet =
        kind === "char"
          ? { kind, char: "•", size: 100000, font: { kind: "name", value: "Arial" } }
          : kind === "number"
            ? { kind, scheme: "arabicPeriod", startAt: 1 }
            : kind === "image"
              ? { kind, assetId: images[0]!.id, size: 100000 }
              : { kind: "none" };
    }
    if (bullet.kind === "char") {
      if (dirty.has("symbol") && fields.value("symbol") !== "custom") {
        bullet.char = fields.value("symbol");
        if (bullet.char === "●") {
          bullet.char = "l";
          bullet.font = { kind: "name", value: "Wingdings" };
        } else if (bullet.char === "•") bullet.font = { kind: "name", value: "Arial" };
        else if (presetFont) delete bullet.font;
      }
      if (dirty.has("char")) {
        const value = fields.value("char");
        const input = fields.fields.get("char") as HTMLInputElement;
        input.setCustomValidity([...value].length > 2 ? "記号は2文字以内にしてください" : "");
        if (!input.reportValidity()) return;
        bullet.char = value;
        if (presetFont) delete bullet.font;
      }
    }
    if (bullet.kind === "number") {
      if (dirty.has("scheme")) bullet.scheme = fields.value("scheme") as typeof bullet.scheme;
      if (dirty.has("restart")) bullet.restart = fields.value("restart") === "true";
      if (dirty.has("startAt")) {
        bullet.startAt = fields.number("startAt");
        bullet.restart = true;
      }
    }
    if (bullet.kind === "image" && dirty.has("asset")) bullet.assetId = fields.value("asset");
    if (bullet.kind !== "none" && (dirty.has("sizeKind") || dirty.has("bulletSize"))) {
      if (fields.value("sizeKind") === "points")
        bullet.sizePoints = dirty.has("sizeKind")
          ? Math.max(100, Math.min(400000, Math.round((style.size * (bullet.size ?? 100000)) / 100000)))
          : Math.round(fields.number("bulletSize") * 100);
      else {
        bullet.size = dirty.has("sizeKind")
          ? Math.max(25000, Math.min(400000, Math.round(((bullet.sizePoints ?? style.size) / style.size) * 100000)))
          : Math.round(fields.number("bulletSize") * 1000);
        delete bullet.sizePoints;
      }
    }
    if (bullet.kind === "char" || bullet.kind === "number") {
      if (dirty.has("colorMode")) {
        if (fields.value("colorMode") === "text") delete bullet.color;
        else
          bullet.color = colorValue(
            fields.fields.get("bulletColor") as HTMLInputElement,
            b.kind === "char" || b.kind === "number" ? (b.color ?? style.color) : style.color,
            theme,
          );
      }
      if (dirty.has("bulletColor")) bullet.color = colorValue(fields.fields.get("bulletColor") as HTMLInputElement, style.color, theme);
      if (dirty.has("fontMode") && fields.value("fontMode") === "text") delete bullet.font;
      else if (dirty.has("fontMode") || dirty.has("bulletFont")) bullet.font = { kind: "name", value: fields.value("bulletFont") };
      // 記号フォント専用コードを通常のフォントへ持ち出すと、丸ではなく文字化けになる。
      if (wingdingsCircle && bullet.kind === "char" && (dirty.has("fontMode") || dirty.has("bulletFont"))) {
        if (fontNameOf(bullet.font, theme).toLowerCase() !== "wingdings") bullet.char = "●";
      }
    }
    if (!sameJson(bullet, b)) apply({ bullet });
    dirty.clear();
  });
  paragraphs.onChange(() => {
    const own = format()?.paragraph;
    if (!own) return;
    const dirty = paragraphs.dirty;
    const props: ParagraphProps = {};
    if (dirty.has("marginLeft") || dirty.has("marker")) {
      // The indent is the place of the marker from the text, and moving one of them leaves the other where it is.
      const marginLeft = dirty.has("marginLeft") ? points(paragraphs.number("marginLeft")) : own.marginLeft;
      if (dirty.has("marginLeft")) props.marginLeft = marginLeft;
      props.indent = (dirty.has("marker") ? points(paragraphs.number("marker")) : own.marginLeft + own.indent) - marginLeft;
    }
    for (const key of ["spaceBefore", "spaceAfter"] as const) {
      const kind = paragraphs.value(`${key}Kind`) as "points" | "percent";
      // A new unit keeps the number, of the paragraph as it is by now unless the person typed another.
      if (dirty.has(key)) props[key] = { kind, value: Math.round(paragraphs.number(key) * SPACING_UNITS[kind]) };
      else if (dirty.has(`${key}Kind`))
        props[key] = { kind, value: Math.round((own[key].value / SPACING_UNITS[own[key].kind]) * SPACING_UNITS[kind]) };
    }
    if (Object.keys(props).length) apply(props);
    dirty.clear();
  });
  const tabs = new PropertyFields(paragraphs.parent.parentElement!, "タブ位置");
  const step = tabs.input("step", "既定のタブ間隔 (pt)", (p.defaultTabSize ?? points(36)) / EMU_PER_POINT, "number");
  step.min = "0.1";
  step.max = "4032";
  step.required = true;
  for (const [i, tab] of (p.tabs ?? []).entries()) {
    const pos = tabs.input(`pos${i}`, `タブ${i + 1}の位置 (pt)`, tab.position / EMU_PER_POINT, "number");
    pos.min = "0";
    pos.max = "4032";
    pos.required = true;
    tabs.select(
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
    tabs.button(`タブ${i + 1}を削除`, () => {
      const own = format()?.paragraph.tabs;
      if (own?.[i]) apply({ tabs: own.filter((_, index) => index !== i) });
    });
  }
  tabs.button("タブ位置を追加", () => {
    const own = format()?.paragraph;
    if (!own || (own.tabs?.length ?? 0) >= 32) return;
    const position = Math.min(points(4032), Math.max(0, ...(own.tabs ?? []).map((t) => t.position)) + (own.defaultTabSize ?? points(36)));
    apply({ tabs: [...(own.tabs ?? []), { position, align: "left" }] });
  });
  tabs.onChange(() => {
    const own = format()?.paragraph;
    if (!own) return;
    const { dirty } = tabs;
    const changed = (own.tabs ?? []).map((tab, i) => ({
      position: dirty.has(`pos${i}`) ? points(tabs.number(`pos${i}`)) : tab.position,
      align: dirty.has(`align${i}`) ? (tabs.value(`align${i}`) as typeof tab.align) : tab.align,
    }));
    apply({
      ...(dirty.has("step") && { defaultTabSize: points(tabs.number("step")) }),
      ...(own.tabs && { tabs: changed.sort((a, b) => a.position - b.position) }),
    });
  });
}

// The marks and the indents of paragraphs.
import type { SlideCanvas } from "@ptica/canvas";
import {
  applyColorEdit,
  type Bullet,
  changeListLevel,
  type FontRef,
  type ImageAsset,
  type Paragraph,
  points,
  sameJson,
  type TextFormat,
  type TextStyle,
  type TextStylePatch,
  type Theme,
} from "@ptica/core/engine";
import { cssFontFamily } from "@ptica/renderer/adapter";
import { choiceGrid } from "./choice-grid.ts";
import { attachPaint, colorEdit } from "./color-field.ts";
import { redrawControls } from "./control-places.ts";
import { attachFields } from "./fields-popover.ts";
import { type FontSources, fontOf, fontValue } from "./font-picker.ts";
import { iconButton } from "./icon-controls.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { storedNumber } from "./units.ts";

export type ParagraphProps = Partial<Omit<Paragraph, "inlines" | "endStyle">>;

/** The paragraphs that the fields are for. */
interface ParagraphTarget {
  /** The format as it is at that moment, which can be newer than the one the fields show. */
  format(): Pick<TextFormat, "style" | "paragraph"> | null;
  readonly mixed: ReadonlySet<string>;
  readonly theme: Theme;
  readonly fonts?: FontSources | undefined;
  apply(style: TextStylePatch, paragraph: ParagraphProps): void;
}
export interface BulletOptions {
  /** The images of the document, for a bullet that is one of them. */
  readonly images: readonly ImageAsset[];
  imageUrl(image: ImageAsset): string | undefined;
  /** Lets the person choose a file for the bullet. */
  importImage(): void;
  changeLevel(direction: -1 | 1): void;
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
export const BULLET_KINDS = {
  none: { icon: "noBullets", label: "なし" },
  char: { icon: "bullets", label: "記号" },
  number: { icon: "numbers", label: "番号" },
} as const;

export const LEVEL_NAMES = { up: "段を上げる", down: "段を下げる" } as const;
/** Changes the level of the paragraphs of the selected text. */
export const changeBulletLevel = (canvas: SlideCanvas, edit: ApplyEdit, direction: -1 | 1): void =>
  edit((deck) => canvas.text.targets().flatMap((target) => changeListLevel(deck, target, direction)), "箇条書きの階層変更");

type CharBullet = Extract<Bullet, { kind: "char" }>;
const fontNameOf = (font: FontRef, theme: Theme): string => (font.kind === "name" ? font.value : theme.fonts[font.value].latin);
const inFont = ({ font }: CharBullet, name: string, theme: Theme) => !!font && fontNameOf(font, theme).toLowerCase() === name;
/** PowerPoint takes the large circle from Wingdings, where its code is that of the letter l. */
const isCircle = (bullet: CharBullet, theme: Theme) => inFont(bullet, "wingdings", theme) && ["\uf06c", "l"].includes(bullet.char);
const symbolOf = (bullet: CharBullet, theme: Theme) => (isCircle(bullet, theme) ? "●" : bullet.char);

/** The bullet with another symbol, in the font that PowerPoint gives it. */
function withSymbol(bullet: CharBullet, symbol: string, theme: Theme): Bullet {
  if (symbol === "●") return { ...bullet, char: "l", font: { kind: "name", value: "Wingdings" } };
  if (symbol === "•") return { ...bullet, char: symbol, font: { kind: "name", value: "Arial" } };
  const { font, ...rest } = bullet;
  // The font of these two was for them alone.
  const preset = isCircle(bullet, theme) || (bullet.char === "•" && inFont(bullet, "arial", theme));
  return { ...rest, char: symbol, ...(font && !preset && { font }) };
}
function withFont(bullet: Exclude<Bullet, { kind: "none" | "image" }>, font: FontRef | undefined, theme: Theme): Bullet {
  const { font: _, ...rest } = bullet;
  const next = { ...rest, ...(font && { font }) };
  // The code of a symbol font would show as another character in a text font.
  return bullet.kind === "char" && next.kind === "char" && isCircle(bullet, theme) && !isCircle(next, theme)
    ? { ...next, char: "●" }
    : next;
}

/** A change of the bullets, made from the paragraphs as they are when it applies. */
type BulletEdit = (bullet: Bullet, style: TextStyle) => Bullet;
const editBullet = (target: ParagraphTarget, edit: BulletEdit): void => {
  const own = target.format();
  if (!own) return;
  const { bullet } = own.paragraph;
  const next = edit(bullet, own.style);
  if (!sameJson(next, bullet)) target.apply({}, { bullet: next });
};

/** The kind and the level of the bullets, and what opens the choices of a kind. */
export function bulletFields(parent: HTMLElement, target: ParagraphTarget, options: BulletOptions): void {
  const drawn = target.format();
  if (!drawn) return;
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent);
  const { kind } = drawn.paragraph.bullet;
  const row = fields.row("箇条書き", () => {
    fields.segments("bullet", "箇条書き", BULLET_KINDS, target.mixed.has("bullet") || kind === "image" ? undefined : kind);
    const more = iconButton(doc, "記号の種類・色・開始番号", "chevron");
    more.dataset.fieldKey = "bulletChoices";
    attachFields(more, { label: "箇条書き", draw: (host) => bulletChoices(host, target, options) });
    fields.append(more);
    for (const [direction, label, icon] of [
      [-1, LEVEL_NAMES.up, "outdent"],
      [1, LEVEL_NAMES.down, "indent"],
    ] as const)
      fields.append(iconButton(doc, label, icon, () => options.changeLevel(direction)));
  });
  row.classList.add("pg-row-tight");
  fields.onChange(() => editBullet(target, () => newBullet(fields.value("bullet") as keyof typeof DEFAULTS)));
}

const SYMBOLS = ["•", "–", "○", "●", "■", "□", "◆", "✓"] as const;
const SCHEMES = [
  ["arabicPeriod", "1."],
  ["arabicParenR", "1)"],
  ["circleNumDbPlain", "①"],
  ["alphaUcPeriod", "A."],
  ["alphaLcPeriod", "a."],
  ["romanUcPeriod", "I."],
  ["romanLcPeriod", "i."],
] as const satisfies readonly (readonly [Extract<Bullet, { kind: "number" }>["scheme"], string])[];
const MAX_SYMBOL = 2;

/** The marks to choose from, by their kinds, and how the one that holds looks. */
function bulletChoices(host: HTMLElement, target: ParagraphTarget, options: BulletOptions): void {
  const drawn = target.format();
  if (!drawn) return;
  const { theme, mixed } = target;
  const doc = host.ownerDocument;
  const bullet: Bullet = mixed.has("bullet") ? { kind: "none" } : drawn.paragraph.bullet;
  const fields = new PropertyFields(host, undefined, target.fonts);
  const redraw = () =>
    redrawControls(host, () => {
      host.replaceChildren();
      bulletChoices(host, target, options);
    });
  // An image is chosen among many, so its tab alone changes nothing yet. The popover remembers it while it is open.
  const tab = host.dataset.tab === "image" ? "image" : bullet.kind === "none" ? undefined : bullet.kind;
  const tabs = fields.segments("bulletKind", "箇条書きの種類", { char: "記号", number: "番号", image: "画像" }, tab, true);
  tabs.addEventListener("change", (event) => {
    event.stopPropagation();
    if (tabs.value === "image") host.dataset.tab = "image";
    else {
      delete host.dataset.tab;
      const kind = tabs.value as "char" | "number";
      editBullet(target, (own) => (own.kind === kind ? own : newBullet(kind)));
    }
    redraw();
  });
  const grid = (label: string, cells: readonly { label: string; checked: boolean; dress(cell: HTMLElement): void; edit: BulletEdit }[]) => {
    const node = choiceGrid(
      doc,
      label,
      4,
      cells.map(({ edit, ...cell }) => ({ ...cell, choose: () => editBullet(target, edit) })),
    );
    node.classList.add("pg-mark-grid");
    fields.append(node);
  };

  if (tab === "image")
    grid(
      "箇条書きの画像",
      options.images.map((image, index) => ({
        label: `画像 ${index + 1}`,
        checked: bullet.kind === "image" && bullet.assetId === image.id,
        dress: (cell) => {
          const url = options.imageUrl(image);
          if (url) cell.style.backgroundImage = `url(${JSON.stringify(url)})`;
        },
        edit: (own) => ({ kind: "image", size: 100000, ...(own.kind === "image" && own), assetId: image.id }),
      })),
    );
  else if (tab === "number")
    grid(
      "番号の形",
      SCHEMES.map(([scheme, label]) => ({
        label,
        checked: bullet.kind === "number" && bullet.scheme === scheme,
        dress: (cell) => cell.append(label),
        edit: (own) => ({ ...(own.kind === "number" ? own : DEFAULTS.number), scheme }),
      })),
    );
  else {
    const symbol = bullet.kind === "char" ? symbolOf(bullet, theme) : undefined;
    const choose =
      (symbol: string): BulletEdit =>
      (own) =>
        withSymbol(own.kind === "char" ? own : DEFAULTS.char, symbol, theme);
    grid(
      "記号",
      SYMBOLS.map((mark) => ({
        label: mark,
        checked: mark === symbol,
        dress: (cell) => cell.append(mark),
        edit: choose(mark),
      })),
    );
    const other = symbol !== undefined && !(SYMBOLS as readonly string[]).includes(symbol) ? symbol : "";
    const char = fields.input("char", "ほかの文字", other);
    char.placeholder = "例　→";
    char.addEventListener("input", () =>
      char.setCustomValidity([...char.value].length > MAX_SYMBOL ? `${MAX_SYMBOL}文字までにしてください` : ""),
    );
    if (bullet.kind === "char" && bullet.font) char.style.fontFamily = cssFontFamily(fontNameOf(bullet.font, theme));
  }
  if (tab === "image") fields.button("画像を選ぶ", options.importImage, "image");
  // How the marks look, once there are some.
  if (bullet.kind !== "none" && bullet.kind === tab) {
    if (bullet.kind === "number") {
      const radio = `bullet-start-${crypto.randomUUID()}`;
      const restart = bullet.restart === true;
      fields.check("continue", "前の番号から続ける", !restart, { radio });
      fields.row("", () => {
        fields.check("restart", "番号を決める", restart, { radio, caption: "番号を決める" });
        fields.number("startAt", "始めの番号", bullet.startAt, { min: 1, max: 32767, whole: true });
      });
    }
    const inherit = "本文と同じ";
    if (bullet.kind !== "image")
      fields.font("bulletFont", "箇条書きのフォント", bullet.font && fontValue(bullet.font), {
        caption: "フォント",
        inherit,
        theme: { fonts: theme.fonts, script: "latin" },
      });
    const percent = { unit: "percent", min: 25, max: 400 } as const,
      point = { unit: "textPt", min: 1, max: 4000 } as const;
    fields.number("bulletSize", "箇条書きの大きさ", bullet.sizePoints ?? bullet.size ?? 100000, {
      ...(bullet.sizePoints === undefined ? { ...percent, or: point } : { ...point, or: percent }),
      caption: "大きさ",
    });
    if (bullet.kind !== "image") {
      const color = fields.color("bulletColor", "箇条書きの色", bullet.color ?? drawn.style.color, theme, { caption: "色" });
      attachPaint(color, {
        kind: bullet.color ? "solid" : "none",
        kinds: ["none", "solid"],
        none: inherit,
        choose: (kind) =>
          editBullet(target, (own, style) => {
            if (own.kind !== "char" && own.kind !== "number") return own;
            const { color: _, ...rest } = own;
            return kind === "none" ? rest : { ...own, color: own.color ?? style.color };
          }),
      });
    }
  }

  fields.onChange((event) => {
    const { dirty } = fields;
    const input = fields.fields.get("bulletColor") as HTMLInputElement | undefined;
    const paint = input && colorEdit(event, input);
    editBullet(target, (own, style) => {
      let next = own;
      if (dirty.has("char") && fields.value("char"))
        next = withSymbol(own.kind === "char" ? own : DEFAULTS.char, fields.value("char"), theme);
      if (next.kind === "number") {
        if (dirty.has("continue")) next = { ...next, restart: false };
        if (dirty.has("restart")) next = { ...next, restart: true };
        if (dirty.has("startAt")) next = { ...next, startAt: fields.stored("startAt"), restart: true };
      }
      if (next.kind !== "none" && dirty.has("bulletSize")) {
        const { stored, unit } = fields.typed("bulletSize")!;
        const { sizePoints: _, ...rest } = next;
        next = unit === "percent" ? { ...rest, size: stored } : { ...next, sizePoints: stored };
      }
      if (next.kind === "char" || next.kind === "number") {
        if (dirty.has("bulletFont"))
          next = withFont(next, fields.value("bulletFont") ? fontOf(fields.value("bulletFont")) : undefined, theme);
        if (paint && paint.kind !== "none" && next.kind !== "none" && next.kind !== "image")
          next = { ...next, color: applyColorEdit(next.color ?? style.color, paint) };
      }
      return next;
    });
    dirty.clear();
  });
}

const DEFAULT_TAB = points(36);
/** The most that PowerPoint takes for an indent and a tab stop, in cm. */
const MAX_INDENT = 142.24;
const MAX_TABS = 32;
const TAB_ALIGNS = { left: "左", center: "中央", right: "右", decimal: "小数点" } as const;

/** Where the lines of a paragraph start, and where the Tab key goes. */
export function indentFields(parent: HTMLElement, target: ParagraphTarget): void {
  const paragraph = target.format()?.paragraph;
  if (!paragraph) return;
  const own = () => target.format()?.paragraph;
  const fields = new PropertyFields(parent);
  fields.details("字下げと Tab", "paragraphDetails");
  fields.number("first", "1行目の位置(cm)", paragraph.marginLeft + paragraph.indent, {
    unit: "textCm",
    min: -MAX_INDENT,
    max: 2 * MAX_INDENT,
    caption: "1行目",
    mixed: target.mixed.has("marker"),
  });
  fields.number("others", "2行目からの位置(cm)", paragraph.marginLeft, {
    unit: "textCm",
    min: 0,
    max: MAX_INDENT,
    caption: "2行目から",
    mixed: target.mixed.has("marginLeft"),
  });
  fields.number("step", "Tab の幅(cm)", paragraph.defaultTabSize ?? DEFAULT_TAB, {
    unit: "textCm",
    min: 0.01,
    max: MAX_INDENT,
    caption: "Tab の幅",
  });
  for (const [i, tab] of (paragraph.tabs ?? []).entries()) {
    const name = `止まる位置${i + 1}`;
    fields.row("止まる位置", () => {
      fields.number(`pos${i}`, `${name}(cm)`, tab.position, { unit: "textCm", min: 0, max: MAX_INDENT });
      fields.append(
        iconButton(parent.ownerDocument, `${name}を消す`, "trash", () => {
          const tabs = own()?.tabs;
          if (tabs?.[i]) target.apply({}, { tabs: tabs.filter((_, index) => index !== i) });
        }),
      );
    });
    fields.segments(`align${i}`, `${name}の揃え`, TAB_ALIGNS, tab.align);
  }
  fields.button(
    "止まる位置を足す",
    () => {
      const now = own();
      if (!now || (now.tabs?.length ?? 0) >= MAX_TABS) return;
      const last = Math.max(0, ...(now.tabs ?? []).map((tab) => tab.position));
      const position = Math.min(storedNumber(MAX_INDENT, "textCm"), last + (now.defaultTabSize ?? DEFAULT_TAB));
      target.apply({}, { tabs: [...(now.tabs ?? []), { position, align: "left" }] });
    },
    "plus",
  );
  fields.onChange(() => {
    const now = own();
    if (!now) return;
    const { dirty } = fields;
    const props: ParagraphProps = {};
    if (dirty.has("others") || dirty.has("first")) {
      // The document counts the first line from the others. Moving one of them leaves the other where it is.
      const marginLeft = dirty.has("others") ? fields.stored("others") : now.marginLeft;
      if (dirty.has("others")) props.marginLeft = marginLeft;
      props.indent = (dirty.has("first") ? fields.stored("first") : now.marginLeft + now.indent) - marginLeft;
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

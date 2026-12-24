// A field for a color or a fill. The input holds the color that its section reads, and the color popover changes it.
import { type Color, type PaintEdit, resolveColor, type Theme } from "@ptica/core/app-api";
import { withColorAlpha } from "@ptica/core/engine";
import { fieldChevron } from "./icon-controls.ts";
import { OPAQUE } from "./units.ts";

export const THEME_COLOR_LABELS: Record<keyof Theme["colors"], string> = {
  dk1: "濃色 1",
  lt1: "淡色 1",
  dk2: "濃色 2",
  lt2: "淡色 2",
  accent1: "アクセント 1",
  accent2: "アクセント 2",
  accent3: "アクセント 3",
  accent4: "アクセント 4",
  accent5: "アクセント 5",
  accent6: "アクセント 6",
  hlink: "ハイパーリンク",
  folHlink: "表示済みリンク",
};
const toneName = (color: Color) => {
  const mod = color.transforms?.find((t) => t.kind === "lumMod")?.value;
  const off = color.transforms?.find((t) => t.kind === "lumOff")?.value;
  return off ? `・明るさ +${off / 1000}%` : mod !== undefined ? `・明るさ −${(100000 - mod) / 1000}%` : "";
};
/** The name of a color of the theme, or the code of any other. */
export const colorName = (color: Color, theme: Theme): string =>
  color.kind === "theme" ? THEME_COLOR_LABELS[color.value] + toneName(color) : `#${resolveColor(color, theme)}`;
/** The same color, apart from its opacity. */
export const colorKey = (color: Color): string => JSON.stringify([color.kind, color.value, color.transforms ?? []]);

export type PaintKind = "none" | "solid" | "gradient" | "pattern" | "image";
export const PAINT_KINDS: Record<PaintKind, string> = {
  none: "なし",
  solid: "単色",
  gradient: "グラデーション",
  pattern: "柄",
  image: "画像",
};
/** What a color field offers besides one color. */
export interface PaintSource {
  readonly kind: PaintKind;
  /** The kinds to choose from, at the top of the popover. */
  readonly kinds: readonly PaintKind[];
  /** What it means to have no color, such as 本文と同じ. The field then shows the color that holds in its place. */
  readonly none?: string;
  /** The CSS background that shows a paint of more than one color. */
  readonly css?: string | undefined;
  /** Gives the document another kind of paint. */
  choose(kind: PaintKind): void;
  /** The fields of a paint that is not one color. */
  render?(host: HTMLElement): void;
}
const paints = new WeakMap<HTMLInputElement, PaintSource>();
export const paintOf = (input: HTMLInputElement): PaintSource | undefined => paints.get(input);
export const paintName = (kind: PaintKind, source: PaintSource | undefined): string =>
  kind === "none" ? (source?.none ?? PAINT_KINDS.none) : PAINT_KINDS[kind];

/** Tells the field and its popover to show the color again. It changes nothing in the document. */
export const COLOR_DISPLAY_EVENT = "ptica-color-display";
const display = (input: HTMLInputElement) => {
  input.dispatchEvent(new input.ownerDocument.defaultView!.Event(COLOR_DISPLAY_EVENT));
};

export function attachPaint(input: HTMLInputElement, source: PaintSource): void {
  paints.set(input, source);
  if (source.kind === "none") input.dataset.empty = "true";
  else delete input.dataset.empty;
  display(input);
}

const selected = new WeakMap<HTMLInputElement, Color>();
/** What the field holds, to put it back after a drag that the person gave up. */
export function colorState(input: HTMLInputElement): () => void {
  const color = selected.get(input);
  const { value } = input;
  const { colorAlpha, mixed, empty } = input.dataset;
  return () => {
    if (color) selected.set(input, color);
    else selected.delete(input);
    input.value = value;
    for (const [name, kept] of Object.entries({ colorAlpha, mixed, empty }))
      if (kept === undefined) delete input.dataset[name];
      else input.dataset[name] = kept;
    display(input);
  };
}
/** Gives the field a color, before the document has it. */
export function holdColor(input: HTMLInputElement, color: Color, theme: Theme): void {
  selected.set(input, color);
  input.value = `#${resolveColor(color, theme)}`;
  if (input.dataset.colorAlpha !== undefined) input.dataset.colorAlpha = String(color.alpha ?? OPAQUE);
  delete input.dataset.empty;
}

/** Lets the field have an opacity, and shows the one of the color. */
export function enableColorAlpha(input: HTMLInputElement, color?: Color): void {
  if (color) selected.set(input, color);
  input.dataset.colorAlpha = String(color?.alpha ?? OPAQUE);
  display(input);
}

/** The color that the field shows. To tell what a change event changed, use colorEdit. */
export function colorValue(input: HTMLInputElement, previous?: Color, theme?: Theme): Color {
  const choice = selected.get(input);
  const alpha = input.dataset.colorAlpha === undefined ? previous?.alpha : Number(input.dataset.colorAlpha);
  if (choice) return withColorAlpha(choice, alpha);
  if (previous && theme && resolveColor(previous, theme).toLowerCase() === input.value.slice(1).toLowerCase()) return previous;
  return withColorAlpha({ kind: "rgb", value: input.value.slice(1).toUpperCase() }, alpha);
}

/** What a change event of the field changed: the color, its opacity, or that there is none any more. */
export function colorEdit(event: Event | undefined, input: HTMLInputElement): PaintEdit | undefined {
  if (event?.target !== input) return undefined;
  if (event instanceof input.ownerDocument.defaultView!.CustomEvent) return event.detail as PaintEdit;
  return { kind: "color", color: { kind: "rgb", value: input.value.slice(1).toUpperCase() } };
}

/** Says in the field that the colors of the selection differ. */
export function markColorMixed(input: HTMLInputElement): void {
  input.dataset.mixed = "true";
  display(input);
}

/** Shows a sample and the name of the color around the input, which lies over them and takes the press. */
export function colorField(input: HTMLInputElement, theme: Theme): HTMLElement {
  const doc = input.ownerDocument;
  const part = (className: string) => {
    const node = doc.createElement("span");
    node.className = className;
    return node;
  };
  const field = part("pg-control pg-color"),
    sample = part("pg-color-sample"),
    paint = part("pg-color-paint"),
    name = part("pg-color-name");
  sample.append(paint);
  input.replaceWith(field);
  field.append(sample, name, fieldChevron(doc), input);
  const show = () => {
    const source = paints.get(input);
    const { mixed, empty } = input.dataset;
    const alpha = Number(input.dataset.colorAlpha ?? OPAQUE);
    const single = !source || source.kind === "solid";
    const none = empty === "true";
    sample.toggleAttribute("data-mixed", mixed === "true");
    const blank = none && source?.none === undefined;
    sample.toggleAttribute("data-none", blank && !mixed);
    paint.style.background = mixed || blank ? "" : (source?.css ?? input.value);
    paint.style.opacity = single && !source?.css ? String(alpha / OPAQUE) : "";
    name.textContent = mixed
      ? "混在"
      : none
        ? paintName("none", source)
        : single
          ? `${colorName(colorValue(input), theme)}${alpha < OPAQUE ? ` ${alpha / 1000}%` : ""}`
          : PAINT_KINDS[source.kind];
    field.title = name.textContent;
  };
  show();
  const changed = (event: Event) => {
    // The colors still differ after a change of their opacity alone.
    if (colorEdit(event, input)?.kind !== "alpha") delete input.dataset.mixed;
    show();
  };
  input.addEventListener("input", changed);
  input.addEventListener("change", changed);
  input.addEventListener(COLOR_DISPLAY_EVENT, show);
  return field;
}

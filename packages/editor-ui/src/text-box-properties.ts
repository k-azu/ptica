// How a shape and its text fit together.
import type { Operation, ShapeElement, TextBody } from "@ptica/core/engine";
import { type ApplyEdit, elementEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { measure, OPAQUE } from "./units.ts";

export const TEXT_BOX_TITLE = "枠と文字";
export const VERTICAL_NAME = "文字の向き";

export const AUTOFITS = [
  ["none", "しない"],
  ["resizeShape", "枠を文字に合わせる"],
  ["shrinkText", "はみ出す文字を縮める"],
] as const;
const VERTICALS = [
  ["horz", "横書き"],
  ["eaVert", "縦書き"],
  ["wordArtVertRtl", "縦書き（英数字も縦）"],
  ["vert", "右へ90°"],
  ["vert270", "左へ90°"],
] as const;
/** The directions that Office itself does not offer for Japanese and English, by the names they get when a document has them. */
const RARE_VERTICALS: Partial<Record<string, string>> = { wordArtVert: "縦書き（左から右）", mongolianVert: "モンゴル式縦書き" };

export const autofitSummary = ({ autofit: { kind } }: TextBody): string =>
  kind === "none" ? "自動調整なし" : AUTOFITS.find(([own]) => own === kind)![1];

type Vertical = NonNullable<TextBody["vertical"]>;
const unlistedVertical = (vertical: Vertical): string => RARE_VERTICALS[vertical] ?? vertical;
export const verticalSummary = (vertical: Vertical, mixed: boolean): string =>
  mixed ? "混在" : (VERTICALS.find(([value]) => value === vertical)?.[1] ?? unlistedVertical(vertical));
/** Whether the letters stand below each other, and how a kana and a Latin letter are turned. */
const TURNS: Record<Vertical, readonly [stacked: boolean, kana: number, latin: number]> = {
  horz: [false, 0, 0],
  eaVert: [true, 0, 90],
  mongolianVert: [true, 0, 90],
  wordArtVert: [true, 0, 0],
  wordArtVertRtl: [true, 0, 0],
  vert: [true, 90, 90],
  vert270: [true, -90, -90],
};
/** A kana and a Latin letter as the direction puts them. */
function verticalPicture(vertical: string, doc: Document): Node {
  const [stacked, ...turns] = TURNS[vertical as Vertical];
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  for (const [name, value] of Object.entries({ viewBox: "0 0 20 20", width: "20", height: "20", "aria-hidden": "true" }))
    svg.setAttribute(name, value);
  // A text that is turned to the left starts at the bottom.
  const letters = turns[0]! < 0 ? ["A", "あ"] : ["あ", "A"];
  letters.forEach((letter, index) => {
    const text = doc.createElementNS(svg.namespaceURI, "text");
    const along = 5 + index * 10;
    const attributes = {
      transform: `translate(${stacked ? `10 ${along}` : `${along} 10`}) rotate(${turns[letter === "あ" ? 0 : 1]})`,
      "text-anchor": "middle",
      "dominant-baseline": "central",
      "font-size": "10",
      "font-weight": "600",
      fill: "currentColor",
    };
    for (const [name, value] of Object.entries(attributes)) text.setAttribute(name, value);
    text.textContent = letter;
    svg.append(text);
  });
  return svg;
}
export function verticalField(parent: HTMLElement, vertical: Vertical, mixed: boolean, apply: (vertical: Vertical) => void): void {
  const fields = new PropertyFields(parent);
  fields.select("vertical", VERTICAL_NAME, VERTICALS, vertical, {
    mixed,
    unlisted: unlistedVertical(vertical),
    picture: verticalPicture,
  });
  fields.onChange(() => apply(fields.value("vertical") as Vertical));
}

type Side = keyof TextBody["insets"];
const SIDES = [
  ["left", "左"],
  ["right", "右"],
  ["top", "上"],
  ["bottom", "下"],
] as const satisfies readonly (readonly [Side, string])[];
/** Two sides at once, as long as they are alike. */
const PAIRS = [
  ["left", "横", ["left", "right"]],
  ["top", "縦", ["top", "bottom"]],
] as const satisfies readonly (readonly [Side, string, readonly Side[]])[];

type Insets = TextBody["insets"];
export interface EachSide {
  /** Whether the person asked for a field for each side. */
  readonly eachSide: boolean;
  setEachSide(on: boolean): void;
}
/** The insets of the texts. The returned function gives the insets of a text with what the person changed, if anything. */
export function insetFields(
  fields: PropertyFields,
  held: readonly Insets[],
  { eachSide, setEachSide }: EachSide,
): (insets: Insets) => Insets | undefined {
  const differ = held.some((insets) => PAIRS.some(([, , [one, other]]) => insets[one] !== insets[other]));
  const pairs: readonly (readonly [Side, string, readonly Side[]])[] =
    differ || eachSide ? SIDES.map(([side, caption]) => [side, caption, [side]]) : PAIRS;
  const row = fields.row("余白", () => {
    for (const [side, caption] of pairs)
      fields.number(side, `${caption}の余白(cm)`, held[0]![side], {
        unit: "textCm",
        min: 0,
        caption,
        mixed: held.some((insets) => insets[side] !== held[0]![side]),
      });
  });
  row.classList.add("pg-row-pairs");
  const each = fields.check("eachSide", "辺ごとに変える", differ || eachSide, { rebuildOnChange: false });
  each.disabled = differ;
  if (differ) each.closest("label")!.title = "左右か上下の余白が違うので、辺ごとに出しています";
  each.addEventListener("change", (event) => {
    event.stopPropagation();
    setEachSide(each.checked);
  });
  return (insets) => {
    const changed = pairs.flatMap(([key, , sides]) => (fields.dirty.has(key) ? sides.map((side) => [side, fields.stored(key)]) : []));
    return changed.length ? { ...insets, ...Object.fromEntries(changed) } : undefined;
  };
}

export function textBoxFields(parent: HTMLElement, shape: ShapeElement, apply: ApplyEdit, eachSide: EachSide): void {
  const text = shape.text!;
  const { autofit } = text;
  const fields = new PropertyFields(parent);
  fields.select("autofit", "自動調整", AUTOFITS, autofit.kind);
  if (autofit.kind === "shrinkText" && (autofit.fontScale ?? OPAQUE) < OPAQUE)
    fields.note(`今は ${measure(autofit.fontScale!, "percent")}`);
  fields.check("wrap", "枠の幅で折り返す", text.wrap);
  const changedInsets = insetFields(fields, [text.insets], eachSide);
  fields.onChange(() =>
    apply(
      elementEdit(shape.id, "shape", ({ id, text }): Operation[] => {
        if (!text) return [];
        const props: Partial<Pick<TextBody, "autofit" | "wrap" | "insets">> = {};
        const kind = fields.value("autofit") as TextBody["autofit"]["kind"];
        if (fields.dirty.has("autofit") && kind !== text.autofit.kind) props.autofit = { kind };
        if (fields.dirty.has("wrap")) props.wrap = fields.checked("wrap");
        const insets = changedInsets(text.insets);
        if (insets) props.insets = insets;
        return Object.keys(props).length ? [{ type: "setTextBodyProps", elementId: id, props }] : [];
      }),
      `${TEXT_BOX_TITLE}の変更`,
    ),
  );
}

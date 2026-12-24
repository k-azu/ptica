// How a shape and its text fit together.
import type { Operation, ShapeElement, TextBody } from "@ptica/core/engine";
import { type ApplyEdit, elementEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";

const AUTOFITS = [
  ["none", "自動調整なし"],
  ["resizeShape", "図形をテキストに合わせる"],
  ["shrinkText", "はみ出すテキストを縮小"],
] as const;
const VERTICALS = [
  ["horz", "横書き"],
  ["eaVert", "縦書き"],
  ["vert", "右へ90度回転"],
  ["vert270", "左へ90度回転"],
  ["wordArtVertRtl", "縦積み"],
] as const;
/** The directions that Office itself does not offer for Japanese and English, by the names they get when a document has them. */
const RARE_VERTICALS: Partial<Record<string, string>> = { wordArtVert: "縦積み（左から右）", mongolianVert: "モンゴル式縦書き" };

export const autofitSummary = (text: TextBody): string => AUTOFITS.find(([kind]) => kind === text.autofit.kind)![1];

type Vertical = NonNullable<TextBody["vertical"]>;
const unlistedVertical = (vertical: Vertical): string => RARE_VERTICALS[vertical] ?? vertical;
export const verticalSummary = (vertical: Vertical, mixed: boolean): string =>
  mixed ? "混在" : (VERTICALS.find(([value]) => value === vertical)?.[1] ?? unlistedVertical(vertical));
export function verticalField(parent: HTMLElement, vertical: Vertical, mixed: boolean, apply: (vertical: Vertical) => void): void {
  const fields = new PropertyFields(parent);
  fields.select("vertical", "文字の方向", VERTICALS, vertical, { mixed, unlisted: unlistedVertical(vertical) });
  fields.onChange(() => apply(fields.value("vertical") as Vertical));
}

export function textBoxFields(parent: HTMLElement, shape: ShapeElement, apply: ApplyEdit): void {
  const text = shape.text!;
  const fields = new PropertyFields(parent);
  fields.select("autofit", "自動調整", AUTOFITS, text.autofit.kind);
  fields.check("wrap", "図形内でテキストを折り返す", text.wrap);
  fields.details("余白", "insets");
  for (const [name, ...sides] of [
    ["横", ["left", "左"], ["right", "右"]],
    ["縦", ["top", "上"], ["bottom", "下"]],
  ] as const)
    fields.row(name, () => {
      for (const [side, caption] of sides) fields.number(side, `${caption}余白(pt)`, text.insets[side], { unit: "pt", min: 0, caption });
    });
  fields.onChange(() =>
    apply(
      elementEdit(shape.id, "shape", ({ id, text }): Operation[] => {
        if (!text) return [];
        const props: Partial<Pick<TextBody, "autofit" | "wrap" | "insets">> = {};
        const kind = fields.value("autofit") as TextBody["autofit"]["kind"];
        if (fields.dirty.has("autofit") && kind !== text.autofit.kind) props.autofit = { kind };
        if (fields.dirty.has("wrap")) props.wrap = fields.checked("wrap");
        const sides = (["left", "top", "right", "bottom"] as const).filter((side) => fields.dirty.has(side));
        if (sides.length) props.insets = { ...text.insets, ...Object.fromEntries(sides.map((side) => [side, fields.stored(side)])) };
        return Object.keys(props).length ? [{ type: "setTextBodyProps", elementId: id, props }] : [];
      }),
      "テキストボックスの設定",
    ),
  );
}

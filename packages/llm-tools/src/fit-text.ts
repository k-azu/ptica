import { type Deck, locateElement, type Operation, type SlideIssue, type TextMeasurer } from "@ptica/core/app-api";
import { expandTextFrames } from "@ptica/core/engine";
import { type Static, Type } from "typebox";
import type { Command } from "./definitions.ts";
import { pt } from "./read-points.ts";
import { editError } from "./tool-error.ts";

const Id = Type.String({ minLength: 1, maxLength: 200, pattern: "^[A-Za-z0-9._:-]+$" });

export const FitText = Type.Object(
  {
    type: Type.Literal("fitText"),
    slideId: Id,
    elementIds: Type.Optional(Type.Array(Id, { minItems: 1, maxItems: 1000, uniqueItems: true })),
  },
  {
    additionalProperties: false,
    description:
      "Expand top-level text frames to fit measured text without shrinking them. Unwrapped frames also grow in width. Preserve font size and autofit settings. Omit elementIds to fit all overflowing top-level shapes. Addresses text-overflow issues from inspect_slide.",
  },
);
export type FitText = Static<typeof FitText>;

/** 収まる枠を自動拡張の計算で求め、拡張だけを適用する。計算は Core の expandTextFrames と共有する。 */
export function fitText(deck: Deck, command: FitText, measure?: TextMeasurer): Operation[] {
  if (!measure) throw editError("measurement-required", "fitText requires host text measurement. Specify height on hosts without it.");
  return expandTextFrames(deck, command.slideId, command.elementIds, measure);
}

/** LLMへ返す検査結果。寸法・超過量・修正量はptで、そのままpropose_editsへ渡せる修正の編集を付ける。 */
export type IssueWithEdits = Omit<SlideIssue, "suggestions"> & {
  suggestions: (Omit<SlideIssue["suggestions"][number], "dx" | "dy"> & {
    dxPt?: number;
    dyPt?: number;
    edit?:
      | Extract<Command, { type: "fitText" | "moveBy" | "setParagraphStyle" }>
      | { type: "updateContent"; elementId: string; width: number };
  })[];
};
const lengths = <T extends object>(value: T): T =>
  Object.fromEntries(Object.entries(value).map(([key, n]) => [key, typeof n === "number" ? pt(n) : n])) as T;
/** 枠の移動・拡張は、表のセル・グループ内には付けない。 */
export function withEditSuggestions(deck: Deck, slideId: string, issues: readonly SlideIssue[]): IssueWithEdits[] {
  return issues.map((issue) => {
    const { available, required, excess, overflow } = issue;
    const loc = locateElement(deck, issue.elementId);
    const direct = loc?.parentId === null && !issue.cellId;
    return {
      ...issue,
      ...(available ? { available: lengths(available) } : {}),
      ...(required ? { required: lengths(required) } : {}),
      ...(excess ? { excess: lengths(excess) } : {}),
      ...(overflow ? { overflow: lengths(overflow) } : {}),
      suggestions: issue.suggestions.map(({ dx, dy, ...suggestion }) => {
        const result: IssueWithEdits["suggestions"][number] = {
          ...lengths(suggestion),
          ...(dx !== undefined ? { dxPt: pt(dx) } : {}),
          ...(dy !== undefined ? { dyPt: pt(dy) } : {}),
        };
        // 縦横比の崩れは、幅を保って高さを表示範囲の比に戻す編集をそのまま渡せる形にする。
        if (issue.code === "image-distorted") result.edit = { type: "updateContent", elementId: issue.elementId, width: result.width ?? 0 };
        else if (issue.code === "text-line-overlap")
          result.edit = {
            type: "setParagraphStyle",
            target: { elementId: issue.elementId, ...(issue.cellId ? { cellId: issue.cellId } : {}) },
            props: { lineSpacing: { percent: 100 } },
          };
        else if (direct && issue.code === "text-overflow" && suggestion.action === "resize-text")
          result.edit = { type: "fitText", slideId, elementIds: [issue.elementId] };
        else if (direct && suggestion.action === "move")
          result.edit = { type: "moveBy", elementIds: [issue.elementId], dxPt: pt(dx ?? 0), dyPt: pt(dy ?? 0) };
        return result;
      }),
    };
  });
}

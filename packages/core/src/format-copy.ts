import { getTextBody, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Fill, Line, OuterShadow, Paragraph, SlideElement, TextStyle } from "./drawing-view.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { setTableCellProps } from "./table.ts";
import { resolvePosition, styleAt, type TextStylePatch, textLength } from "./text.ts";
import { setParagraphStyle, setTextStyle, type TextTarget } from "./text-format.ts";

type ParagraphFormat = Pick<Paragraph, "align" | "lineSpacing" | "spaceBefore" | "spaceAfter">;

/** 要素と文字の書式。文字の内容・リンク・言語は含めない。 */
export interface CopiedFormat {
  fill?: Fill;
  line?: Line;
  /** null は影なしの書式として写す。 */
  shadow?: OuterShadow | null;
  /** The opacity of a picture. Null copies an opaque picture. Only a picture takes it. */
  alpha?: number | null;
  text?: { style: TextStylePatch; paragraph: ParagraphFormat };
}

function stylePatch(style: TextStyle): TextStylePatch {
  const { link: _link, lang: _lang, ...patch } = style;
  return { ...patch, caps: style.caps ?? "none" };
}

function textFormat(deck: Deck, target: TextTarget): NonNullable<CopiedFormat["text"]> {
  const body = getTextBody(deck, target.elementId, target.cellId, target.textSlot);
  const position = target.from ?? 0;
  // styleAt は位置の直前の文字を返すので、範囲の先頭の文字を読むために1つ進める。
  const style = styleAt(body, Math.min(position + 1, textLength(body)));
  const { align, lineSpacing, spaceBefore, spaceAfter } = body.paragraphs[resolvePosition(body, position).index]!;
  return { style: stylePatch(style), paragraph: { align, lineSpacing, spaceBefore, spaceAfter } };
}

/** 要素かセルの書式を読む。範囲のある target は、その先頭の文字の書式を読む。 */
export function copyFormat(deck: Deck, target: TextTarget): CopiedFormat {
  const element = locateElement(deck, target.elementId)?.element;
  if (!element) throw new OperationError("not-found", "Source element for formatting not found.");
  if (element.type === "custom" && target.textSlot) return { text: textFormat(deck, target) };
  if (element.type === "shape") {
    const { fill, line, shadow } = element;
    return { fill, line, shadow: shadow ?? null, ...(element.text ? { text: textFormat(deck, target) } : {}) };
  }
  if (element.type === "image") return { line: element.line, shadow: element.shadow ?? null, alpha: element.alpha ?? null };
  if (element.type === "table") {
    const cell = element.cells.find((c) => c.id === target.cellId) ?? element.cells[0]!;
    return { fill: cell.fill, text: textFormat(deck, { ...target, cellId: cell.id }) };
  }
  throw new OperationError("invalid-target", "Cannot copy formatting from this element.");
}

function textOperations(deck: Deck, target: TextTarget, text: NonNullable<CopiedFormat["text"]>): Operation[] {
  const ranged = target.from !== undefined && target.from !== target.to;
  // 選択した範囲には文字の書式だけを写す（PowerPointの書式のコピーと同じ）。
  return [...setTextStyle(deck, target, text.style), ...(ranged ? [] : setParagraphStyle(deck, target, text.paragraph))];
}

function elementOperations(deck: Deck, element: SlideElement, format: CopiedFormat): Operation[] {
  switch (element.type) {
    case "group":
      return element.children.flatMap((child) => elementOperations(deck, child, format));
    case "image":
      return [
        {
          type: "setElementProps",
          elementId: element.id,
          props: {
            ...(format.line ? { line: format.line } : {}),
            ...(format.shadow !== undefined ? { shadow: format.shadow } : {}),
            ...(format.alpha !== undefined ? { alpha: format.alpha } : {}),
          },
        },
      ];
    case "shape": {
      const line = isLineGeometry(element.geometry);
      const props = {
        ...(format.fill && !line ? { fill: format.fill } : {}),
        ...(format.line ? { line: format.line } : {}),
        ...(format.shadow !== undefined ? { shadow: format.shadow } : {}),
      };
      return [
        ...(Object.keys(props).length ? [{ type: "setElementProps" as const, elementId: element.id, props }] : []),
        ...(format.text && element.text ? textOperations(deck, { elementId: element.id }, format.text) : []),
      ];
    }
    case "custom":
      return format.text
        ? Object.keys(element.textSlots ?? {}).flatMap((textSlot) =>
            textOperations(deck, { elementId: element.id, textSlot }, format.text!),
          )
        : [];
    case "table":
      return format.text
        ? element.cells.flatMap((cell) => textOperations(deck, { elementId: element.id, cellId: cell.id }, format.text!))
        : [];
    default:
      return [];
  }
}

/** Puts a copied format on elements, cells and ranges of text. It leaves out what one of them cannot have, as a fill of an image. */
export function applyFormat(deck: Deck, target: TextTarget | readonly TextTarget[], format: CopiedFormat): Operation[] {
  const cells = new Map<string, string[]>();
  const operations = [target].flat().flatMap((one) => {
    const element = locateElement(deck, one.elementId)?.element;
    if (!element) throw new OperationError("not-found", "Formatting destination not found.");
    const ranged = one.from !== undefined && one.from !== one.to;
    if (ranged || one.textSlot) return format.text ? textOperations(deck, one, format.text) : [];
    if (!one.cellId || element.type !== "table") return elementOperations(deck, element, format);
    cells.set(element.id, [...(cells.get(element.id) ?? []), one.cellId]);
    return format.text ? textOperations(deck, { elementId: element.id, cellId: one.cellId }, format.text) : [];
  });
  // A fill replaces the list of all cells of a table with the one of now, so it comes before the text.
  const { fill } = format;
  return [...(fill ? [...cells].flatMap(([id, cellIds]) => setTableCellProps(deck, id, cellIds, { fill })) : []), ...operations];
}

import { getTextBody, locateElement } from "./apply.ts";
import { defaultBulletIndent } from "./bullet-defaults.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Paragraph, TextBody, TextStyle } from "./drawing-view.ts";
import { points } from "./factory.ts";
import { sameJson } from "./snapshot.ts";
import { surfaceSource } from "./surface.ts";
import {
  applyStylePatch,
  inlineLength,
  paragraphLength,
  resolvePosition,
  TextRangeError,
  type TextStylePatch,
  textLength,
} from "./text.ts";

/**
 * Where a text body is: the text of a shape, a cell of a table (cellId), or a named text of a custom element (textSlot).
 * Text operations name their body with the same fields.
 */
export interface TextLocation {
  elementId: string;
  cellId?: string | undefined;
  textSlot?: string | undefined;
}

/** A range of a text body. Without from and to, the whole body. With them, the half-open range [from, to). */
export interface TextTarget extends TextLocation {
  from?: number;
  to?: number;
}

/** Replaces every paragraph of a text body, which is `body` now, and keeps the settings of the body, such as its insets. */
export function replaceParagraphs(target: TextLocation, body: TextBody, paragraphs: Paragraph[]): Operation[] {
  const { elementId, cellId, textSlot } = target;
  const ref = { elementId, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) };
  // replaceText keeps the properties of the first paragraph, so a separate operation sets them.
  const { inlines: _, ...first } = paragraphs[0]!;
  const props = {
    ...first,
    tabs: first.tabs ?? null,
    defaultTabSize: first.defaultTabSize ?? null,
    latinLineBreak: first.latinLineBreak ?? null,
    fontAlign: first.fontAlign ?? null,
  };
  return [
    { type: "replaceText", ...ref, from: 0, to: textLength(body), paragraphs },
    { type: "setParagraphProps", ...ref, index: 0, props },
  ];
}

/** 図形・セルの文字書式。本文全体への指定では空段落と段落末も更新する。 */
export function setTextStyle(deck: Deck, target: TextTarget, style: TextStylePatch): Operation[] {
  const { elementId, cellId, textSlot } = target;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const from = target.from ?? 0,
    to = target.to ?? textLength(body);
  if (from > to) throw new TextRangeError(`Reversed text range: ${from} > ${to}`);
  resolvePosition(body, from);
  resolvePosition(body, to);
  const ref = { elementId, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) };
  const operations: Operation[] = [{ type: "formatText", ...ref, from, to, style }];
  let start = 0;
  for (const [index, p] of body.paragraphs.entries()) {
    const end = start + paragraphLength(p);
    if ((target.from === undefined && target.to === undefined) || (from <= end && end < to) || (from === to && from === end))
      operations.push({ type: "setParagraphProps", ...ref, index, props: { endStyle: applyStylePatch(p.endStyle, style) } });
    start = end + 1;
  }
  return operations;
}

/**
 * Changes the text run by run, from the format that each run has, as for a new opacity that leaves the colors as they are.
 * Without a range it changes empty paragraphs and the ends of paragraphs too.
 */
export function mapTextStyle(deck: Deck, target: TextTarget, map: (style: TextStyle) => TextStylePatch): Operation[] {
  const { elementId, cellId, textSlot } = target;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const from = target.from ?? 0,
    to = target.to ?? textLength(body);
  if (from > to) throw new TextRangeError(`Reversed text range: ${from} > ${to}`);
  resolvePosition(body, from);
  resolvePosition(body, to);
  const ref = { elementId, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}) };
  const operations: Operation[] = [];
  let start = 0;
  for (const [index, p] of body.paragraphs.entries()) {
    let position = start;
    for (const inline of p.inlines) {
      const next = position + inlineLength(inline);
      const left = Math.max(from, position),
        right = Math.min(to, next);
      if (left < right) operations.push({ type: "formatText", ...ref, from: left, to: right, style: map(inline.style) });
      position = next;
    }
    if ((target.from === undefined && target.to === undefined) || (from <= position && position < to))
      operations.push({
        type: "setParagraphProps",
        ...ref,
        index,
        props: { endStyle: applyStylePatch(p.endStyle, map(p.endStyle)) },
      });
    start = position + 1;
  }
  return operations;
}

/** 選択に含まれる段落の書式を変更。末尾が次段落の先頭なら、その段落は含めない。 */
export function setParagraphStyle(
  deck: Deck,
  target: TextTarget,
  props: Omit<Extract<Operation, { type: "setParagraphProps" }>["props"], "endStyle">,
): Operation[] {
  const { elementId, cellId, textSlot } = target;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const from = target.from ?? 0,
    to = target.to ?? textLength(body);
  if (from > to) throw new TextRangeError(`Reversed text range: ${from} > ${to}`);
  const first = resolvePosition(body, from),
    last = resolvePosition(body, to);
  const end = (target.from !== undefined || target.to !== undefined) && to > from && last.offset === 0 ? last.index - 1 : last.index;
  return Array.from({ length: end - first.index + 1 }, (_, i) => {
    const p = body.paragraphs[first.index + i]!;
    const next =
      i && props.bullet?.kind === "number" && props.bullet.restart
        ? { ...props, bullet: { ...props.bullet, restart: false } }
        : { ...props };
    // 初回と種類の切り替えで、記号の位置を保ちながら標準の最小ぶら下げを確保する。
    // 本文・記号のサイズだけの変更と、同時に渡された明示的な位置指定には補正しない。
    if (
      next.bullet &&
      next.bullet.kind !== "none" &&
      next.bullet.kind !== p.bullet.kind &&
      props.marginLeft === undefined &&
      props.indent === undefined
    ) {
      const size = p.inlines[0]?.style.size ?? p.endStyle.size;
      const hanging = Math.max(-p.indent, defaultBulletIndent(size, next.bullet.kind === "number"));
      const marker = p.marginLeft + Math.min(0, p.indent);
      next.marginLeft = Math.max(0, Math.min(points(56 * 72), marker + hanging));
      next.indent = -hanging;
    }
    if (p.bullet.kind !== "none" && next.bullet?.kind === "none") {
      // 解除後は記号のあった位置へ本文を戻す。階層や元の段落の余白は維持する。
      if (props.marginLeft === undefined) next.marginLeft = Math.max(0, p.marginLeft + Math.min(0, p.indent));
      if (props.indent === undefined) next.indent = 0;
    }
    return {
      type: "setParagraphProps",
      elementId,
      ...(cellId ? { cellId } : {}),
      ...(textSlot ? { textSlot } : {}),
      index: first.index + i,
      props: next,
    };
  });
}

/**
 * Moves only bullets by one level. With formats for the levels in the layout, or in the master for a layout, the text
 * takes those of the new level and keeps what was set by hand.
 */
export function changeListLevel(deck: Deck, target: TextTarget, direction: -1 | 1): Operation[] {
  const body = getTextBody(deck, target.elementId, target.cellId, target.textSlot);
  const location = locateElement(deck, target.elementId)!;
  const source = target.cellId
    ? undefined
    : surfaceSource(deck, location.surface)?.elements.find((el) => el.id === location.element.placeholder?.sourceId);
  const levels = source?.type === "shape" ? source.text?.paragraphs : undefined;
  const operations: Operation[] = [];
  let offset = 0;
  const starts = body.paragraphs.map((p) => {
    const start = offset;
    offset += paragraphLength(p) + 1;
    return start;
  });
  for (const op of setParagraphStyle(deck, target, {})) {
    if (op.type !== "setParagraphProps") continue;
    const p = body.paragraphs[op.index]!;
    const level = Math.max(0, Math.min(8, p.level + direction));
    if (p.bullet.kind === "none" || level === p.level) continue;
    const old = levels?.find((q) => q.level === p.level),
      next = levels?.find((q) => q.level === level);
    const step = old && next ? next.marginLeft - old.marginLeft : direction * points(36);
    const props: Extract<Operation, { type: "setParagraphProps" }>["props"] = {
      level,
      marginLeft: Math.max(0, Math.min(points(56 * 72), p.marginLeft + step)),
    };
    if (old && next) {
      for (const key of [
        "align",
        "indent",
        "lineSpacing",
        "spaceBefore",
        "spaceAfter",
        "bullet",
        "tabs",
        "defaultTabSize",
        "latinLineBreak",
        "fontAlign",
      ] as const)
        if (sameJson(p[key], old[key])) Object.assign(props, { [key]: next[key] });
      const oldStyle = old.inlines[0]?.style ?? old.endStyle,
        newStyle = next.inlines[0]?.style ?? next.endStyle;
      const patch = (actual: TextStyle): TextStylePatch =>
        Object.fromEntries(
          (Object.keys(newStyle) as (keyof TextStyle)[])
            .filter((key) => sameJson(actual[key], oldStyle[key]) && !sameJson(oldStyle[key], newStyle[key]))
            .map((key) => [key, newStyle[key]]),
        );
      props.endStyle = applyStylePatch(p.endStyle, patch(p.endStyle));
      let from = starts[op.index]!;
      for (const inline of p.inlines) {
        const to = from + (inline.type === "text" ? inline.text.length : 1);
        const style = patch(inline.style);
        if (from < to && Object.keys(style).length) operations.push({ type: "formatText", elementId: target.elementId, from, to, style });
        from = to;
      }
    }
    operations.push({ ...op, props });
  }
  return operations;
}

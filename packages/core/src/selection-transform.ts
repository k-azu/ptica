import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Frame, SlideElement, TextBody, TextStyle } from "./drawing-view.ts";
import { supportsTransform, walkElements } from "./element-traits.ts";
import { angleRadians, contentFrame, normalizeAngle, visualBounds } from "./geometry.ts";
import { type ResizeDirection, resizeFactor, resizeHandlePoint } from "./resize-frame.ts";

interface Point {
  x: number;
  y: number;
}
type Corner = "nw" | "ne" | "sw" | "se";
const OPPOSITE: Record<Corner, ResizeDirection> = { nw: "se", ne: "sw", sw: "ne", se: "nw" };

/** The elements to transform as one, which must share the same parent, so that they use the same coordinates. */
function together(deck: Deck, ids: readonly string[]): SlideElement[] {
  const found = [...new Set(ids)].map((id) => locateElement(deck, id));
  const first = found[0];
  if (!first || found.some((loc) => !loc || loc.slideIndex !== first.slideIndex || loc.parentId !== first.parentId))
    throw new OperationError("invalid-target", "Select elements on the same slide and in the same group.");
  return found.map((loc) => loc!.element);
}

/**
 * The frame around elements that transform as one: that of a single element, turned like the element, or the bounding box
 * of several.
 */
export function selectionFrame(deck: Deck, ids: readonly string[]): Frame {
  const elements = together(deck, ids);
  if (elements.length === 1) return contentFrame(elements[0]!);
  const boxes = elements.map(visualBounds);
  const x = Math.min(...boxes.map((b) => b.x)),
    y = Math.min(...boxes.map((b) => b.y));
  const cx = Math.max(...boxes.map((b) => b.x + b.cx)) - x,
    cy = Math.max(...boxes.map((b) => b.y + b.cy)) - y;
  return { x, y, cx, cy, rot: 0, flipH: false, flipV: false };
}

/** Scales a group with its children, text and lines when one corner moves along the group's own axes. */
export function resizeGroup(deck: Deck, id: string, corner: "nw" | "ne" | "sw" | "se", dx: number, dy: number): Operation[] {
  const group = locateElement(deck, id)?.element;
  if (group?.type !== "group") throw new OperationError("invalid-resize", "Specify a group, a corner, and a finite displacement.");
  return resizeSelection(deck, [id], corner, dx, dy);
}

/**
 * Scales elements as one, as a group scales its children, when a corner of their selectionFrame moves by a displacement
 * along the axes of that frame. The opposite corner stays where it is.
 */
export function resizeSelection(deck: Deck, ids: readonly string[], corner: Corner, dx: number, dy: number): Operation[] {
  if (!Object.hasOwn(OPPOSITE, corner) || ![dx, dy].every(Number.isFinite))
    throw new OperationError("invalid-resize", "Specify a corner and a finite displacement.");
  const frame = selectionFrame(deck, ids);
  if (frame.cx <= 0 && frame.cy <= 0) throw new OperationError("invalid-resize", "Cannot scale elements with zero dimensions.");
  const factor = resizeFactor(frame, corner, dx, dy),
    fixed = resizeHandlePoint(frame, OPPOSITE[corner]);
  return together(deck, ids).flatMap((el) => scaleElement(el, factor, fixed));
}

/** Turns elements as one by an angle in 1/60000 degree around the center of their selectionFrame. */
export function rotateSelection(deck: Deck, ids: readonly string[], angle: number): Operation[] {
  const elements = together(deck, ids);
  if (!elements.every(supportsTransform)) throw new OperationError("invalid-target", "Select elements other than tables and charts.");
  if (!Number.isFinite(angle)) throw new OperationError("invalid-angle", "Invalid rotation angle.");
  const frame = selectionFrame(deck, ids),
    pivot = { x: frame.x + frame.cx / 2, y: frame.y + frame.cy / 2 },
    turn = Math.round(angle),
    rad = angleRadians(turn);
  return elements.flatMap((el) => {
    const f = el.frame,
      from = { x: f.x + f.cx / 2 - pivot.x, y: f.y + f.cy / 2 - pivot.y };
    const dx = Math.round(from.x * Math.cos(rad) - from.y * Math.sin(rad) - from.x) + 0,
      dy = Math.round(from.x * Math.sin(rad) + from.y * Math.cos(rad) - from.y) + 0;
    return placeElement(el, { ...f, x: f.x + dx, y: f.y + dy, rot: normalizeAngle(f.rot + turn) });
  });
}

/** Gives an element a frame of the same size. The children of a group keep their place in it. */
function placeElement(root: SlideElement, target: Frame): Operation[] {
  const dx = target.x - root.frame.x,
    dy = target.y - root.frame.y;
  const operations: Operation[] = [];
  walkElements([root], (el) => {
    const frame = el === root ? target : { ...el.frame, x: el.frame.x + dx, y: el.frame.y + dy };
    if (el === root || dx || dy) operations.push({ type: "setElementProps", elementId: el.id, props: { frame } });
  });
  return operations;
}

/** Scales an element about a point, with its text, its lines and everything in it, without distorting what is turned. */
export function scaleElement(root: SlideElement, factor: number, fixed: Point): Operation[] {
  const source = root.frame;
  const size = (v: number) => Math.round(v * factor);
  const line = <T extends { kind: "none" } | { kind: "solid"; width: number }>(l: T): T =>
    l.kind === "solid" ? { ...l, width: size(l.width) } : l;
  const style = (s: TextStyle): TextStyle => ({ ...s, size: Math.max(100, size(s.size)), characterSpacing: size(s.characterSpacing) });
  const body = (t: TextBody): TextBody => ({
    ...t,
    insets: { left: size(t.insets.left), top: size(t.insets.top), right: size(t.insets.right), bottom: size(t.insets.bottom) },
    paragraphs: t.paragraphs.map((p) => ({
      ...p,
      marginLeft: size(p.marginLeft),
      indent: size(p.indent),
      lineSpacing: p.lineSpacing.kind === "points" ? { ...p.lineSpacing, value: size(p.lineSpacing.value) } : p.lineSpacing,
      spaceBefore: p.spaceBefore.kind === "points" ? { ...p.spaceBefore, value: size(p.spaceBefore.value) } : p.spaceBefore,
      spaceAfter: p.spaceAfter.kind === "points" ? { ...p.spaceAfter, value: size(p.spaceAfter.value) } : p.spaceAfter,
      endStyle: style(p.endStyle),
      inlines: p.inlines.map((i) => ({ ...i, style: style(i.style) })),
    })),
  });
  const operations: Operation[] = [];
  const scaled = (value: number, extent: number, origin: number) =>
    Math.round(origin + (value + extent / 2 - origin) * factor - size(extent) / 2) + 0;
  const target = { x: scaled(source.x, source.cx, fixed.x), y: scaled(source.y, source.cy, fixed.y) };
  walkElements([root], (el) => {
    const f = el.frame;
    const place = el === root ? target : { x: target.x + size(f.x - source.x), y: target.y + size(f.y - source.y) };
    const frame = { ...f, ...place, cx: size(f.cx), cy: size(f.cy) };
    const props: Extract<Operation, { type: "setElementProps" }>["props"] = { frame };
    if (el.type === "shape" || el.type === "image") props.line = line(el.line);
    if (el.type === "shape" && el.text) props.text = body(el.text);
    if (el.type === "table") {
      props.columns = el.columns.map((c) => ({ ...c, width: size(c.width) }));
      props.rows = el.rows.map((r) => ({ ...r, height: size(r.height) }));
      frame.cx = props.columns.reduce((a, b) => a + b.width, 0);
      frame.cy = props.rows.reduce((a, b) => a + b.height, 0);
      props.cells = el.cells.map((c) => ({
        ...c,
        text: body(c.text),
        borders: { left: line(c.borders.left), right: line(c.borders.right), top: line(c.borders.top), bottom: line(c.borders.bottom) },
      }));
    }
    operations.push({ type: "setElementProps", elementId: el.id, props });
    if (el.type === "custom") {
      for (const [textSlot, original] of Object.entries(el.textSlots ?? {})) {
        const text = body(original),
          target = { elementId: el.id, textSlot };
        operations.push({ type: "setTextBodyProps", ...target, props: { insets: text.insets } });
        let from = 0;
        for (const [index, paragraph] of text.paragraphs.entries()) {
          const { inlines, ...props } = paragraph;
          operations.push({ type: "setParagraphProps", ...target, index, props });
          for (const inline of inlines) {
            const to = from + (inline.type === "text" ? inline.text.length : 1);
            if (to > from)
              operations.push({
                type: "formatText",
                ...target,
                from,
                to,
                style: {
                  size: inline.style.size,
                  characterSpacing: inline.style.characterSpacing,
                },
              });
            from = to;
          }
          from++;
        }
      }
    }
  });
  return operations;
}

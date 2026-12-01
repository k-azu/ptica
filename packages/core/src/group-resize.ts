import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement, TextBody, TextStyle } from "./drawing-view.ts";
import { resizeImage } from "./image.ts";

/** 回転した子を歪めず、文字・罫線も同じ比率で拡大縮小する。 */
export function resizeGroup(deck: Deck, id: string, corner: "nw" | "ne" | "sw" | "se", dx: number, dy: number): Operation[] {
  const group = locateElement(deck, id)?.element;
  if (group?.type !== "group" || !/^(nw|ne|sw|se)$/.test(corner) || ![dx, dy].every(Number.isFinite))
    throw new OperationError("invalid-resize", "Specify a group, a corner, and a finite displacement.");
  if (group.frame.cx <= 0 || group.frame.cy <= 0) throw new OperationError("invalid-resize", "Cannot scale a group with zero dimensions.");
  const frameOp = resizeImage(group, corner, dx, dy)[0]!;
  if (frameOp.type !== "setElementProps" || !frameOp.props.frame)
    throw new OperationError("invalid-resize", "Cannot calculate dimensions.");
  const target = frameOp.props.frame,
    source = group.frame,
    factor = target.cx / source.cx;
  const size = (v: number) => Math.round(v * factor);
  const line = <T extends { kind: "none" } | { kind: "solid"; width: number }>(l: T): T =>
    l.kind === "solid" ? { ...l, width: size(l.width) } : l;
  const style = (s: TextStyle): TextStyle => ({ ...s, size: size(s.size), characterSpacing: size(s.characterSpacing) });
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
  const visit = (el: SlideElement): Operation[] => {
    const f = el.frame;
    const frame =
      el.id === id
        ? target
        : { ...f, x: target.x + size(f.x - source.x), y: target.y + size(f.y - source.y), cx: size(f.cx), cy: size(f.cy) };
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
    const operations: Operation[] = [{ type: "setElementProps", elementId: el.id, props }];
    if (el.type === "custom") {
      for (const [textSlot, original] of Object.entries(el.textSlots ?? {})) {
        const scaled = body(original),
          target = { elementId: el.id, textSlot };
        operations.push({ type: "setTextBodyProps", ...target, props: { insets: scaled.insets } });
        let from = 0;
        for (const [index, paragraph] of scaled.paragraphs.entries()) {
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
    if (el.type === "group") operations.push(...el.children.flatMap(visit));
    return operations;
  };
  return visit(group);
}

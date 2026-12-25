import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Frame, SlideElement } from "./drawing-view.ts";
import { walkElements } from "./element-traits.ts";
import { childFrameToParent, normalizeAngle, parentVectorToFrame } from "./geometry.ts";
import { copyJson } from "./snapshot.ts";
import type { Surface } from "./surface.ts";

/** Elements inside groups as they are on the slide, for edits that measure and move them in the slide's coordinates. */
interface SlideSpace {
  /** The document with the groups around the elements taken apart, so that the elements are directly on their slide. */
  readonly deck: Deck;
  /** Turns the frames that operations on that document set into the frames of the elements inside their groups. */
  operations(operations: readonly Operation[]): Operation[];
}

/** Copies an element and gives it a frame, rounded to whole EMU. The children of a group move with it. */
export function withFrame(element: SlideElement, frame: Frame): SlideElement {
  const next = copyJson(element);
  const target = { ...frame, x: Math.round(frame.x) + 0, y: Math.round(frame.y) + 0 };
  const dx = target.x - element.frame.x,
    dy = target.y - element.frame.y;
  walkElements([next], (el) => {
    el.frame = { ...el.frame, x: el.frame.x + dx, y: el.frame.y + dy };
  });
  next.frame = target;
  return next;
}

/** The groups around an element, from the outside in. */
function groupsAround(deck: Deck, id: string): Extract<SlideElement, { type: "group" }>[] {
  const loc = locateElement(deck, id);
  if (!loc) throw new OperationError("not-found", `Element not found: ${id}`);
  const groups: Extract<SlideElement, { type: "group" }>[] = [];
  let { elements } = loc.surface;
  for (const index of loc.path.slice(0, -1)) {
    const parent = elements[index]!;
    if (parent.type !== "group") break;
    groups.push(parent);
    elements = parent.children;
  }
  return groups;
}

export function slideSpace(deck: Deck, ids: readonly string[]): SlideSpace {
  const opened = new Set(ids.flatMap((id) => groupsAround(deck, id).map((group) => group.id)));
  if (!opened.size) return { deck, operations: (operations) => [...operations] };

  /** The elements that left a group: their frame in it, their frame on the slide, and the frames of the groups. */
  const moved = new Map<string, { inside: Frame; placed: Frame; groups: Frame[] }>();
  const owners = new Map<string, string>();
  const place = (elements: readonly SlideElement[], groups: Frame[]): SlideElement[] =>
    elements.flatMap((element) => {
      if (element.type === "group" && opened.has(element.id)) return place(element.children, [...groups, element.frame]);
      if (!groups.length) return [element];
      const next = withFrame(
        element,
        groups.reduceRight((frame, group) => childFrameToParent(group, frame), element.frame),
      );
      moved.set(element.id, { inside: element.frame, placed: next.frame, groups });
      walkElements([element], (el) => {
        owners.set(el.id, element.id);
      });
      return [next];
    });
  const open = <T extends Surface>(surface: T): T =>
    surface.elements.some((el) => opened.has(el.id)) ? { ...surface, elements: place(surface.elements, []) } : surface;

  const back = (id: string, frame: Frame): Frame => {
    const { inside, placed, groups } = moved.get(id)!;
    // From the change of the center, so that a move is as exact as on the slide in a group that is not turned.
    const change = groups.reduce((vector, group) => parentVectorToFrame(group, vector), {
      x: frame.x + frame.cx / 2 - placed.x - placed.cx / 2,
      y: frame.y + frame.cy / 2 - placed.y - placed.cy / 2,
    });
    const mirrored = groups.filter((group) => group.flipH !== group.flipV).length % 2 === 1;
    const turn = frame.rot - placed.rot;
    return {
      x: Math.round(inside.x + inside.cx / 2 + change.x - frame.cx / 2) + 0,
      y: Math.round(inside.y + inside.cy / 2 + change.y - frame.cy / 2) + 0,
      cx: frame.cx,
      cy: frame.cy,
      rot: normalizeAngle(inside.rot + (mirrored ? -turn : turn)),
      flipH: inside.flipH !== (frame.flipH !== placed.flipH),
      flipV: inside.flipV !== (frame.flipV !== placed.flipV),
    };
  };

  return {
    deck: {
      ...deck,
      slides: deck.slides.map(open),
      ...(deck.masterLayouts && { masterLayouts: deck.masterLayouts.map(open) }),
      ...(deck.masters && { masters: deck.masters.map(open) }),
    },
    operations: (operations) => {
      const set = new Map<string, Frame>();
      for (const op of operations) if (op.type === "setElementProps" && op.props.frame) set.set(op.elementId, op.props.frame);
      return operations.map((op) => {
        const owner = op.type === "setElementProps" && op.props.frame ? owners.get(op.elementId) : undefined;
        if (owner === undefined || op.type !== "setElementProps" || !op.props.frame) return op;
        const from = set.get(owner) ?? moved.get(owner)!.placed,
          to = back(owner, from);
        const frame =
          op.elementId === owner ? to : { ...op.props.frame, x: op.props.frame.x + to.x - from.x, y: op.props.frame.y + to.y - from.y };
        return { ...op, props: { ...op.props, frame } };
      });
    },
  };
}

import { applyOperation, OperationError } from "../apply.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck, SlideElement } from "../drawing-view.ts";
import { sameJson } from "../snapshot.ts";

type Agreement = (final: Deck) => boolean;

// Two edits may converge halfway through a proposal. A later overwrite or deletion must not
// silently undo that agreement. Read the same fields back from the final speculative state.
function agreement(op: Operation, check: (inverse: Operation | undefined) => boolean): Agreement {
  return (final) => {
    try {
      return check(applyOperation(final, op).inverse[0]);
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return false;
    }
  };
}

// Removing a group also removes its remaining descendants. A child already deleted or moved
// out by a human stays out. Every surviving child must be unchanged and in its original order.
function unchangedSubtree(before: SlideElement, current: SlideElement): boolean {
  if (before.type !== "group" || current.type !== "group") return sameJson(before, current);
  return sameJson({ ...before, children: current.children }, current) && unchangedSurvivors(before.children, current.children);
}

function unchangedSurvivors(before: SlideElement[], current: SlideElement[]): boolean {
  let i = 0;
  for (const child of current) {
    while (i < before.length && before[i]!.id !== child.id) i++;
    if (i === before.length || !unchangedSubtree(before[i++]!, child)) return false;
  }
  return true;
}

/**
 * The two applications are speculative. Their undo records describe what each would overwrite.
 * Range and axis transforms protect smaller units than the snapshots used to undo those edits.
 */
export function checkWrites(op: Operation, base: Operation[], current: Operation[]): string | Agreement | undefined {
  const [before, ...baseEffects] = base;
  const [now, ...effects] = current;
  // A detach appends a slide patch to the primary inverse. The same target in two different layouts
  // can remove different constraints and reposition siblings. Compare the complete prior layouts, also when only one
  // version detaches: the edit then removes a layout that a person changed, or loses the detach it was written for.
  if ((effects.length || baseEffects.length) && !sameJson(baseEffects, effects))
    return "The edit would change a layout modified concurrently.";
  if (sameJson(before, now)) return;
  const changed = "The value to overwrite changed concurrently.";
  switch (op.type) {
    case "setSlideProps":
    case "setElementProps":
    case "setDeckProps":
    case "setParagraphProps":
    case "setTextBodyProps": {
      if (!before || !now || before.type !== op.type || now.type !== op.type) return changed;
      const keys = new Set([...Object.keys(before.props), ...Object.keys(now.props)]);
      const agreed: string[] = [];
      for (const key of keys) {
        const value = Reflect.get(now.props, key);
        if (!Object.hasOwn(before.props, key) || !Object.hasOwn(now.props, key)) return changed;
        if (sameJson(Reflect.get(before.props, key), value)) continue;
        if (!Object.hasOwn(op.props, key) || !sameJson(Reflect.get(op.props, key), value))
          return `Changed concurrently: ${"elementId" in op ? op.elementId : "slideId" in op ? op.slideId : "deck"}.${key}`;
        agreed.push(key);
      }
      if (!agreed.length) return;
      return agreement(
        op,
        (final) => final?.type === op.type && agreed.every((key) => sameJson(Reflect.get(final.props, key), Reflect.get(now.props, key))),
      );
    }
    case "setMetadata":
    case "setCustomData":
    case "setCustomFallback":
      return sameJson(op, now) ? agreement(op, (final) => sameJson(final, now)) : changed;
    case "setTableAxisSize":
      return !now || sameJson(op, now) ? undefined : changed;
    case "deleteElement":
      if (
        before?.type === "insertElement" &&
        now?.type === "insertElement" &&
        before.parentId === now.parentId &&
        before.slideId === now.slideId &&
        unchangedSubtree(before.element, now.element)
      )
        return;
      return `The subtree to delete changed concurrently: ${op.elementId}`;
    case "deleteSlide":
      if (
        before?.type === "insertSlide" &&
        now?.type === "insertSlide" &&
        sameJson({ ...before.slide, elements: now.slide.elements }, now.slide) &&
        unchangedSurvivors(before.slide.elements, now.slide.elements)
      )
        return;
      return `The slide to delete changed concurrently: ${op.slideId}`;
    case "deleteAsset":
      if (before?.type === "insertAsset" && now?.type === "insertAsset" && sameJson(before.asset, now.asset)) return;
      return `The asset to delete changed concurrently: ${op.assetId}`;
    case "replaceText":
    case "formatText":
    case "insertTableAxis":
    case "deleteTableAxis":
    case "moveElement":
    case "moveSlide":
    case "insertElement":
    case "insertSlide":
    case "insertAsset":
      return;
    default:
      return op satisfies never;
  }
}

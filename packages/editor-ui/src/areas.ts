// The parts of the editor that F6 goes round.

export interface Area {
  /** Whether the focus is in it. */
  holds(node: Node): boolean;
  /** Gives it the focus. It does not take it while it is closed. */
  focus(): void;
}

const CONTROLS = "button, summary, input, select, textarea, a[href], [tabindex]";

/** Focuses the first control in an element that takes the focus. */
export function focusFirst(element: HTMLElement): void {
  for (const control of element.querySelectorAll<HTMLElement>(CONTROLS)) {
    if (control.tabIndex < 0) continue;
    control.focus({ preventScroll: true });
    if (element.ownerDocument.activeElement === control) return;
  }
}

/** Gives the focus to the open area after or before the one that has it. */
export function stepArea(doc: Document, areas: readonly Area[], by: 1 | -1): void {
  const at = areas.findIndex((area) => area.holds(doc.activeElement!));
  const start = at < 0 && by < 0 ? 0 : at;
  for (let step = 1; step <= areas.length; step++) {
    const area = areas[(start + by * step + areas.length * 2) % areas.length]!;
    area.focus();
    if (area.holds(doc.activeElement!)) return;
  }
}

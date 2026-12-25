// Where a control is among the others, so that a redraw can give the focus back to the control that takes its place.
import { openPopovers } from "./popover.ts";
import { editorRoot } from "./property-edit.ts";

/**
 * The key of each field of root, unique in root. A field is a control that its code marks with data-field-key, as
 * PropertyFields does, and its key is that code key, numbered from the second time root repeats it, as for the text of
 * each SmartArt item. The key does not depend on the wording, so two fields with the same label, such as those of two
 * chart series with the same name, stay apart.
 */
export function fieldKeys(root: HTMLElement): Map<Element, string> {
  const seen = new Map<string, number>();
  const keys = new Map<Element, string>();
  for (const field of root.querySelectorAll<HTMLElement>("[data-field-key]")) {
    const key = field.dataset.fieldKey!;
    const count = seen.get(key) ?? 0;
    seen.set(key, count + 1);
    keys.set(field, count ? `${key}\n${count}` : key);
  }
  return keys;
}

/**
 * Each control of root by a place that a redraw keeps: the key of the last field at or before the control, and how many
 * controls after that field it comes. A field is at its own place. A control that stands in for a field, such as the
 * buttons that iconSegments puts after its select, or the buttons of a section, follows the field before it.
 */
export function controlPlaces(root: HTMLElement): Map<string, HTMLElement> {
  const keys = fieldKeys(root);
  const places = new Map<string, HTMLElement>();
  let field = "";
  let count = 0;
  for (const control of root.querySelectorAll<HTMLElement>("input, select, textarea, button, summary, [tabindex]")) {
    const key = keys.get(control);
    if (key === undefined) count++;
    else [field, count] = [key, 0];
    places.set(`${field}\t${count}`, control);
  }
  return places;
}

/** The place of a control in root, or undefined when it is not one of its controls. */
function placeOf(root: HTMLElement, control: Element | null | undefined): string | undefined {
  return control && root.contains(control) ? [...controlPlaces(root)].find(([, other]) => other === control)?.[0] : undefined;
}

/**
 * Draws the controls of root again. The focus, the text cursor and the open popovers go to the controls that take the
 * places of those that had them, or that come before one that is disabled now. A popover whose control is gone closes.
 */
export function redrawControls(root: HTMLElement, draw: () => void): void {
  const doc = root.ownerDocument;
  const active = doc.activeElement;
  const focused = placeOf(root, active);
  const cursor = active instanceof doc.defaultView!.HTMLInputElement ? [active.selectionStart, active.selectionEnd] : [];
  const popovers = openPopovers(editorRoot(root))
    .filter(({ opener }) => root.contains(opener))
    .map((popover) => [popover, placeOf(root, popover.opener)] as const);
  draw();
  if (focused === undefined && !popovers.length) return;
  const places = controlPlaces(root);
  for (const [popover, place] of popovers) {
    const next = place === undefined ? undefined : places.get(place);
    if (next) popover.follow(next);
    else popover.close();
  }
  let next = focused === undefined ? undefined : places.get(focused);
  // A control that has nothing left to do, such as one that puts something back, leaves the focus to the one before it.
  if (next?.matches(":disabled")) {
    const controls = [...places.values()];
    next = controls.slice(0, controls.indexOf(next)).findLast((control) => !control.matches(":disabled"));
  }
  if (!next || next.contains(doc.activeElement)) return;
  next.focus({ preventScroll: true });
  if (next instanceof doc.defaultView!.HTMLInputElement && typeof cursor[0] === "number" && typeof cursor[1] === "number")
    next.setSelectionRange(cursor[0], cursor[1]);
}

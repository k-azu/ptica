import { editFailed, type SlideCanvas } from "@ptica/canvas";
import { type Deck, locateElement, type Operation, type SlideElement } from "@ptica/core/app-api";

/**
 * Applies what the person did in a field or with a button. run makes the operations from the document as it is at that
 * moment. The document that the control was drawn from can be older, since the panel does not draw itself again while the
 * person uses it, and operations made from it would put back what others changed in the meantime.
 */
export type ApplyEdit = (run: (deck: Deck) => Operation[], label: string, mergeKey?: string) => void;

/**
 * Applies an edit of the panel or the bubble. One that only sets values goes on beside the text that is edited and the
 * image that is cropped. One that adds, moves or removes elements ends that first, and selects what it added.
 */
export function applyEdit(canvas: SlideCanvas, run: (deck: Deck) => Operation[], label: string, mergeKey?: string): void {
  let operations: Operation[];
  try {
    operations = canvas.editor.storeDrawingOperations(run(canvas.editor.drawingDeck()));
  } catch (error) {
    canvas.showFailure(editFailed(label), error);
    return;
  }
  if (operations.every(({ type }) => !/(Slide|Element)$/u.test(type))) {
    if (operations.length) canvas.execute(operations, label, mergeKey);
  } else canvas.editStructure(() => operations, { label, ...(mergeKey !== undefined && { mergeKey }) });
}

/** An edit made from one element as it is when the edit applies. It does nothing once others removed the element. */
export function elementEdit<T extends SlideElement["type"]>(
  id: string,
  type: T,
  run: (element: Extract<SlideElement, { type: T }>, deck: Deck) => Operation[],
): (deck: Deck) => Operation[] {
  return (deck) => {
    const element = locateElement(deck, id)?.element;
    return element?.type === type ? run(element as Extract<SlideElement, { type: T }>, deck) : [];
  };
}

/** The attribute of the root of an editor. A nested editor has its own fields, popovers and edits. */
export const EDITOR_ROOT = "data-editor-root";
export const editorRoot = (node: Element): HTMLElement => node.closest<HTMLElement>(`[${EDITOR_ROOT}]`) ?? (node as HTMLElement);

/** What the fields need of the editor around them. */
interface PropertyEdits {
  /** Makes several edits one step of undo. */
  merge(key: string, run: () => void): void;
  /** Takes that step back. */
  cancel(key: string): void;
  /** Gives the focus to the text that is edited after an operation with the pointer. Returns whether it did. */
  focusText?(): boolean;
}
const editors = new WeakMap<HTMLElement, PropertyEdits>();
export function connectPropertyEdits(root: HTMLElement, edits: PropertyEdits): void {
  editors.set(root, edits);
}

/** For a control that takes the focus back after what it opened, which it leaves to the text then. */
export const focusText = (control: HTMLElement): boolean => editors.get(editorRoot(control))?.focusText?.() ?? false;

/** Tells that such an operation ended, so that the panel makes up for a redraw it held back. */
export const PROPERTY_EDIT_END = "ptica-property-edit-end";
let nextEdit = 0;
const active = new WeakMap<HTMLElement, Map<PropertyEditSession, HTMLElement>>();

/** Whether such an operation is under way in this editor. A nested editor has its own. */
export function propertyEditing(root: HTMLElement): boolean {
  return [...(active.get(root)?.values() ?? [])].some((node) => node.isConnected);
}

/**
 * One operation that changes the slide while it goes on, such as the drag of a color. All its edits are one step of undo,
 * and cancel takes them back. The panel does not redraw meanwhile, since that would take away the control in the person's
 * hand, also when the change comes from others.
 */
export class PropertyEditSession {
  /** Edits of the document pass it as their mergeKey. The next session with the same key goes on with the same step. */
  readonly key: string;
  readonly #node: HTMLElement;
  readonly #root: HTMLElement;
  #ended = false;

  constructor(node: HTMLElement, key = `property-edit-${++nextEdit}`) {
    this.key = key;
    this.#node = node;
    this.#root = editorRoot(node);
    const sessions = active.get(this.#root) ?? new Map<PropertyEditSession, HTMLElement>();
    active.set(this.#root, sessions);
    sessions.set(this, node);
  }

  update(run: (key: string) => void): void {
    if (this.#ended || !this.#node.isConnected) return;
    const edits = editors.get(this.#root);
    if (edits) edits.merge(this.key, () => run(this.key));
    else run(this.key);
  }

  cancel(): void {
    if (this.#ended) return;
    editors.get(this.#root)?.cancel(this.key);
    this.end();
  }

  end(): void {
    if (this.#ended) return;
    this.#ended = true;
    active.get(this.#root)?.delete(this);
    // The panel redraws after the last change of the document in the same event.
    queueMicrotask(() => this.#root.dispatchEvent(new this.#root.ownerDocument.defaultView!.Event(PROPERTY_EDIT_END)));
  }
}

/** What draws all its controls again after a change of the document. */
const REDRAWN = ".pg-properties, .pg-popover";

/**
 * Holds back the redraws of the panel and the popovers while the pointer presses one of their controls and leaves a field
 * with a typed value. The field applies the value then, and a redraw for that would take away the pressed control, and the
 * press with it. Returns what stops this.
 */
export function holdDuringPress(root: HTMLElement): () => void {
  const view = root.ownerDocument.defaultView!;
  const listening = new AbortController();
  const options = { capture: true, signal: listening.signal };
  let typed: EventTarget | null = null;
  const input = ({ target }: Event) => {
    typed = target;
  };
  const change = () => {
    typed = null;
  };
  const press = ({ target, button }: PointerEvent) => {
    const node = target as HTMLElement;
    if (button !== 0 || !typed || typed === node || !node.closest(REDRAWN) || editorRoot(node) !== root) return;
    const session = new PropertyEditSession(node);
    const release = () => {
      for (const type of ["pointerup", "pointercancel"]) view.removeEventListener(type, release, true);
      // The click comes in the same task. What it asks for in the next frame, such as the focus of a new field, comes after this.
      view.requestAnimationFrame(() => session.end());
    };
    for (const type of ["pointerup", "pointercancel"]) view.addEventListener(type, release, true);
  };
  root.addEventListener("input", input, options);
  root.addEventListener("change", change, options);
  root.addEventListener("pointerdown", press, options);
  return () => listening.abort();
}

/** Runs stop when Escape is pressed, before anything else gets the key. Returns what ends that. */
export function onEscape(doc: Document, stop: () => void): () => void {
  const key = (event: KeyboardEvent) => {
    if (event.key !== "Escape" || event.isComposing) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    stop();
  };
  doc.defaultView!.addEventListener("keydown", key, true);
  return () => doc.defaultView!.removeEventListener("keydown", key, true);
}

/**
 * Follows the pointer from a press on node until it lets go. The slide follows at most once for each frame, and Escape puts
 * everything back.
 */
export function followDrag(
  node: HTMLElement,
  start: PointerEvent,
  {
    move,
    restore,
    end,
  }: {
    /** Shows in the control where the pointer is, and returns the edit for it, or undefined when nothing changes. */
    move(event: PointerEvent): (() => void) | undefined;
    /** Shows in the control what it had before the press. */
    restore?(): void;
    /** The pointer let go. moved tells whether the drag changed anything. */
    end?(moved: boolean): void;
  },
): void {
  const view = node.ownerDocument.defaultView!;
  const session = new PropertyEditSession(node);
  let latest: (() => void) | undefined;
  let frame: number | undefined;
  let moved = false;
  const apply = () => {
    if (frame !== undefined) view.cancelAnimationFrame(frame);
    frame = undefined;
    const run = latest;
    latest = undefined;
    if (run) session.update(run);
  };
  const follow = (event: PointerEvent) => {
    const edit = move(event);
    if (!edit) return;
    moved = true;
    latest = edit;
    frame ??= view.requestAnimationFrame(apply);
  };
  const stop = () => {
    offEscape();
    node.removeEventListener("pointermove", follow);
    for (const type of ["pointerup", "pointercancel", "lostpointercapture"]) node.removeEventListener(type, release);
  };
  const release = () => {
    stop();
    apply();
    session.end();
    end?.(moved);
  };
  const offEscape = onEscape(node.ownerDocument, () => {
    stop();
    if (frame !== undefined) view.cancelAnimationFrame(frame);
    restore?.();
    session.cancel();
  });
  node.setPointerCapture?.(start.pointerId);
  node.addEventListener("pointermove", follow);
  for (const type of ["pointerup", "pointercancel", "lostpointercapture"]) node.addEventListener(type, release);
  follow(start);
}

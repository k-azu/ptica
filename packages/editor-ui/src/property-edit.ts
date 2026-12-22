/** Tells that such an operation ended, so that the panel makes up for a redraw it held back. */
export const PROPERTY_EDIT_END = "ptica-property-edit-end";
let nextEdit = 0;
const active = new WeakMap<HTMLElement, Map<string, HTMLElement>>();

/** 同じ編集画面の連続操作だけを調べる。子の編集画面は独立して扱う。 */
export function propertyEditing(root: HTMLElement): boolean {
  return [...(active.get(root)?.values() ?? [])].some((node) => node.isConnected);
}

/**
 * One operation of the color picker or of a gradient drag. The panel does not redraw while one is under way, since that
 * would take away the control in the person's hand, also when the change comes from others.
 */
export class PropertyEditSession {
  readonly key = `property-edit-${++nextEdit}`;
  readonly #node: HTMLElement;
  readonly #root: HTMLElement;
  #ended = false;

  constructor(node: HTMLElement) {
    this.#node = node;
    this.#root = node.closest<HTMLElement>("[data-color-picker-root]") ?? node;
    const sessions = active.get(this.#root) ?? new Map<string, HTMLElement>();
    active.set(this.#root, sessions);
    sessions.set(this.key, node);
  }

  update(run: (key: string) => void): void {
    if (!this.#ended && this.#node.isConnected) run(this.key);
  }

  end(): void {
    if (this.#ended) return;
    this.#ended = true;
    active.get(this.#root)?.delete(this.key);
    // 同じイベント内の最後の文書変更を済ませてから描き直す。
    queueMicrotask(() => this.#root.dispatchEvent(new this.#root.ownerDocument.defaultView!.Event(PROPERTY_EDIT_END)));
  }
}

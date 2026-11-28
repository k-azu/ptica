/** 連続する欄の操作を終えた通知。文書の変更後に書式パネルの描き直しを再開する。 */
export const PROPERTY_EDIT_END = "cupptx-property-edit-end";
let nextEdit = 0;
const active = new WeakMap<HTMLElement, Map<string, HTMLElement>>();

/** 同じ編集画面の連続操作だけを調べる。子の編集画面は独立して扱う。 */
export function propertyEditing(root: HTMLElement): boolean {
  return [...(active.get(root)?.values() ?? [])].some((node) => node.isConnected);
}

/** 色パネルとグラデーションのドラッグで共用する、開始・更新・終了の単位。 */
export class PropertyEditSession {
  readonly key = `property-edit-${++nextEdit}`;
  readonly #node: HTMLElement;
  readonly #root: HTMLElement;
  #active = false;
  #ended = false;

  constructor(node: HTMLElement) {
    this.#node = node;
    this.#root = node.closest<HTMLElement>("[data-color-picker-root]") ?? node;
  }

  update(run: (key: string) => void): void {
    if (this.#ended || !this.#node.isConnected) return;
    this.#active = true;
    let sessions = active.get(this.#root);
    if (!sessions) {
      sessions = new Map();
      active.set(this.#root, sessions);
    }
    sessions.set(this.key, this.#node);
    run(this.key);
  }

  end(): void {
    if (this.#ended) return;
    this.#ended = true;
    if (!this.#active) return;
    active.get(this.#root)?.delete(this.key);
    // 同じイベント内の最後の文書変更を済ませてから描き直す。
    queueMicrotask(() => this.#root.dispatchEvent(new this.#root.ownerDocument.defaultView!.Event(PROPERTY_EDIT_END)));
  }
}

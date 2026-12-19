import { inInteractiveCustom } from "@ptica/renderer/engine";
/** スライド内のスクロールを優先し、上下端からの追加操作で前後のスライドへ移る。 */
export class CanvasScroll {
  readonly #surface: HTMLElement;
  readonly #allowed: () => boolean;
  readonly #move: (direction: -1 | 1) => boolean;
  #last = -Infinity;
  #direction = 0;
  #distance = 0;
  #locked = false;

  constructor(surface: HTMLElement, allowed: () => boolean, move: (direction: -1 | 1) => boolean) {
    this.#surface = surface;
    this.#allowed = allowed;
    this.#move = move;
    surface.addEventListener("wheel", this.#wheel, { passive: false });
    surface.addEventListener("pointerdown", this.#reset);
    surface.ownerDocument.defaultView?.addEventListener("blur", this.#reset);
  }

  #reset = () => {
    this.#last = -Infinity;
    this.#direction = 0;
    this.#distance = 0;
    this.#locked = false;
  };

  #wheel = (event: WheelEvent) => {
    const surface = this.#surface;
    const target = event.target as Element | null;
    if (
      event.defaultPrevented ||
      event.ctrlKey ||
      event.metaKey ||
      event.altKey ||
      event.shiftKey ||
      Math.abs(event.deltaX) >= Math.abs(event.deltaY) ||
      !this.#allowed() ||
      target?.closest?.('input, textarea, select, button, summary, [contenteditable="true"]') ||
      inInteractiveCustom(target)
    ) {
      this.#reset();
      return;
    }
    // 埋め込みUIのスクロールを、スライド移動として扱わない。
    for (let node = target; node && node !== surface; node = node.parentElement) {
      if (
        node.scrollHeight > node.clientHeight &&
        /auto|scroll/.test(surface.ownerDocument.defaultView!.getComputedStyle(node).overflowY)
      ) {
        this.#reset();
        return;
      }
    }
    const direction = event.deltaY > 0 ? 1 : -1;
    // 慣性の末尾まで1回の操作として扱い、1回で複数枚を飛ばさない。
    if (event.timeStamp - this.#last > 220) this.#reset();
    this.#last = event.timeStamp;
    if (this.#locked) {
      event.preventDefault();
      return;
    }
    const remaining = direction > 0 ? surface.scrollHeight - surface.clientHeight - surface.scrollTop : surface.scrollTop;
    if (remaining > 1) {
      this.#distance = 0;
      this.#direction = 0;
      return;
    }
    event.preventDefault();
    if (this.#direction !== direction) this.#distance = 0;
    this.#direction = direction;
    const unit = event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? surface.clientHeight : 1;
    this.#distance += Math.abs(event.deltaY) * unit;
    if (this.#distance < 80) return;
    this.#distance = 0;
    this.#locked = this.#move(direction);
  };

  dispose(): void {
    this.#surface.removeEventListener("wheel", this.#wheel);
    this.#surface.removeEventListener("pointerdown", this.#reset);
    this.#surface.ownerDocument.defaultView?.removeEventListener("blur", this.#reset);
  }
}

export interface MenuItem {
  /**
   * Identifies an item of the default canvas menu, such as "insert-text" or "group", so that a contextMenu option can place
   * its own items next to it, and a host can offer the item elsewhere too. Host items may set their own.
   */
  id?: string;
  label: string;
  disabled?: boolean;
  /** Why the item is disabled, which its tooltip tells. */
  reason?: string;
  shortcut?: string;
  run?: () => void;
  children?: (MenuItem | null)[];
}

/** Where a menu opens: at a point of the pointer, or where a function puts a menu of its size. In client coordinates. */
export type MenuPlace =
  | { readonly x: number; readonly y: number }
  | ((size: { readonly width: number; readonly height: number }) => { left: number; top: number });

/** ホストのメニューから独立し、画面端・キーボード・フォーカス復帰を共通に扱う。 */
export class ContextMenu {
  readonly #root: HTMLElement;
  readonly #doc: Document;
  #panels: { panel: HTMLElement; trigger?: HTMLButtonElement }[] = [];
  #returnFocus: HTMLElement | undefined;
  /** The button that opened the menu. A press on it closes the menu, which one outside would do before the button acts. */
  #button: HTMLElement | undefined;
  readonly #translate: (text: string) => string;
  constructor(root: HTMLElement, translate: (text: string) => string = (text) => text) {
    this.#translate = translate;
    this.#root = root;
    this.#doc = root.ownerDocument;
    this.#doc.addEventListener("pointerdown", this.#outside, true);
    this.#doc.addEventListener("wheel", this.#outside, { capture: true, passive: true });
    this.#doc.defaultView?.addEventListener("resize", this.#dismiss);
    this.#doc.defaultView?.addEventListener("blur", this.#dismiss);
  }
  /** Opening the menu again from the same button closes it. */
  open(items: (MenuItem | null)[], place: MenuPlace, focus: HTMLElement, label: string, button?: HTMLElement): void {
    const again = button !== undefined && button === this.#button;
    this.close(again);
    if (again) return;
    this.#returnFocus = focus;
    this.#button = button;
    button?.setAttribute("aria-expanded", "true");
    this.#show(items, place, label, 0);
  }
  #show(items: (MenuItem | null)[], place: MenuPlace, label: string, depth: number, trigger?: HTMLButtonElement): void {
    this.#trim(depth);
    const panel = this.#doc.createElement("div");
    panel.className = "pg-context-menu";
    panel.setAttribute("role", "menu");
    panel.setAttribute("aria-label", this.#translate(label));
    panel.tabIndex = -1;
    panel.addEventListener("contextmenu", (e) => e.preventDefault());
    const buttons: HTMLButtonElement[] = [];
    for (const item of items) {
      if (!item) {
        const separator = this.#doc.createElement("div");
        separator.setAttribute("role", "separator");
        panel.append(separator);
        continue;
      }
      const button = this.#doc.createElement("button");
      button.type = "button";
      button.setAttribute("role", "menuitem");
      button.tabIndex = -1;
      button.disabled = item.disabled ?? false;
      if (button.disabled && item.reason) button.title = this.#translate(item.reason);
      button.textContent = this.#translate(item.label);
      if (item.shortcut || item.children) {
        const hint = this.#doc.createElement("span");
        hint.className = "pg-menu-hint";
        hint.textContent = item.children ? "›" : item.shortcut!;
        hint.setAttribute("aria-hidden", "true");
        button.append(hint);
      }
      const child = () => {
        const bounds = button.getBoundingClientRect();
        this.#show(item.children!, { x: bounds.right + 4, y: bounds.top }, item.label, depth + 1, button);
        button.setAttribute("aria-expanded", "true");
      };
      if (item.children) {
        button.setAttribute("aria-haspopup", "menu");
        button.setAttribute("aria-expanded", "false");
      }
      button.onclick = () => {
        if (item.children) child();
        else {
          this.close();
          item.run?.();
        }
      };
      button.onkeydown = (event) => {
        if (event.key !== "ArrowRight" || !item.children || button.disabled) return;
        event.preventDefault();
        event.stopPropagation();
        child();
      };
      panel.append(button);
      if (!button.disabled) buttons.push(button);
    }
    panel.onkeydown = (event) => {
      event.stopPropagation();
      const index = buttons.indexOf(this.#doc.activeElement as HTMLButtonElement);
      if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) {
        event.preventDefault();
        const next =
          event.key === "Home"
            ? 0
            : event.key === "End"
              ? buttons.length - 1
              : (index + (event.key === "ArrowDown" ? 1 : -1) + buttons.length) % buttons.length;
        buttons[next]?.focus();
      } else if (event.key === "ArrowLeft" && trigger) {
        event.preventDefault();
        this.#trim(depth);
        trigger.focus();
      } else if (event.key === "Escape" || event.key === "Tab") {
        event.preventDefault();
        this.close();
      }
    };
    this.#root.append(panel);
    this.#panels.push({ panel, ...(trigger ? { trigger } : {}) });
    const view = this.#doc.defaultView!,
      bounds = panel.getBoundingClientRect();
    let { left, top } = typeof place === "function" ? place(bounds) : { left: place.x, top: place.y };
    if (trigger && left + bounds.width > view.innerWidth - 8) left = trigger.getBoundingClientRect().left - bounds.width - 4;
    left = Math.max(8, Math.min(left, view.innerWidth - bounds.width - 8));
    top = Math.max(8, Math.min(top, view.innerHeight - bounds.height - 8));
    Object.assign(panel.style, { left: `${left}px`, top: `${top}px` });
    (buttons[0] ?? panel).focus({ preventScroll: true });
  }
  #trim(depth: number): void {
    for (const entry of this.#panels.splice(depth)) {
      entry.trigger?.setAttribute("aria-expanded", "false");
      entry.panel.remove();
    }
  }
  close(restoreFocus = true): void {
    const opened = this.#panels.length > 0;
    this.#trim(0);
    if (opened && restoreFocus && this.#returnFocus?.isConnected) this.#returnFocus.focus({ preventScroll: true });
    this.#returnFocus = undefined;
    this.#button?.setAttribute("aria-expanded", "false");
    this.#button = undefined;
  }
  #outside = (event: Event) => {
    const target = event.target as Node;
    if (!this.#button?.contains(target) && !this.#panels.some(({ panel }) => panel.contains(target))) this.close(false);
  };
  #dismiss = () => this.close(false);
  dispose(): void {
    this.close(false);
    this.#doc.removeEventListener("pointerdown", this.#outside, true);
    this.#doc.removeEventListener("wheel", this.#outside, true);
    this.#doc.defaultView?.removeEventListener("resize", this.#dismiss);
    this.#doc.defaultView?.removeEventListener("blur", this.#dismiss);
  }
}

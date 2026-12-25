import { isNarrow, isSmall, isTight } from "./breakpoints.ts";
import { type ControlKeys, nameIcon, strokeIcon } from "./icon-controls.ts";
import { openPopovers } from "./popover.ts";
import { focusText } from "./property-edit.ts";
import type { ViewChoices } from "./view-storage.ts";

const paths = {
  slides: "M4 3h16v18H4zM8 7h8M8 12h8M8 17h5",
  panel: "M5 4h14a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2ZM16 8v8",
  sidebarLeft: "M5 4h14a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2ZM8 8v8",
  undo: "M9 6 4 11l5 5M4 11h10a6 6 0 0 1 6 6",
  redo: "m15 6 5 5-5 5M20 11h-10a6 6 0 0 0-6 6",
  plus: "M12 5v14M5 12h14",
  chevronDown: "m6 9 6 6 6-6",
  text: "M4 5h16M12 5v15M8 20h8",
  shape: "M4 4h16v16H4z",
  image: "M3 4h18v16H3zM3 16l6-6 5 5 3-3 4 4M16 8h.01",
  table: "M3 4h18v16H3zM3 10h18M9 4v16M15 4v16",
  chart: "M4 20V4M4 20h17M8 16v-5M13 16V7M18 16V3",
  play: "m8 4 12 8-12 8z",
  download: "M12 3v12m-5-5 5 5 5-5M4 16v5h16v-5",
  save: "M5 3h12l4 4v14H3V3zM7 3v6h10V3M7 21v-8h10v8",
  file: "M6 3h8l5 5v13H6zM14 3v5h5",
  search: "M10.5 4a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13ZM15.5 15.5 21 21",
  arrange: "M5 3v18M8 5h12v4H8zM8 14h8v4H8z",
  edit: "m4 16 11-11 4 4L8 20H4zM13 7l4 4",
  brush: "M4 4h13v5H4zM17 6h3v6h-9v3M9 15h4v6H9z",
  warning: "M12 4 3 20h18zM12 10v5M12 17.5v.01",
  help: "M12 3a9 9 0 1 0 0 18a9 9 0 0 0 0-18zM9.7 9.5a2.4 2.4 0 1 1 3.4 2.2c-.7.4-1.1.8-1.1 1.8M12 16.6v.01",
} as const;
export type IconName = keyof typeof paths;
export function icon(doc: Document, name: IconName): SVGSVGElement {
  return strokeIcon(doc, paths[name], 16);
}
/** Gives a button an icon. Its text becomes its name, and shows beside the icon only when there is a short label for it. */
export function decorateButton(button: HTMLButtonElement, name: IconName, label?: string, keys?: ControlKeys): void {
  const full = button.textContent ?? "";
  nameIcon(button, full, keys);
  const text = button.ownerDocument.createElement("span");
  text.className = "pg-button-label";
  text.textContent = label ?? full;
  button.prepend(icon(button.ownerDocument, name));
  for (const node of [...button.childNodes]) if (node.nodeType === 3) node.remove();
  button.append(text);
  if (label === undefined) button.classList.add("pg-icon-button");
}

/** Assigning the same text still replaces the text node and makes the next layout start at the document root. */
export function setText(node: HTMLElement, text: string): void {
  if (node.textContent !== text) node.textContent = text;
}

/** What the look of a slide says of it in the list and in the markers. */
interface SlideMarks {
  readonly hidden?: boolean;
  /** An agent changed it, and the person has not looked at it since. */
  readonly unseen?: boolean;
  /** The change that is compared left it as it was. */
  readonly unchanged?: boolean;
}
/** The name of a slide in the list and in the markers, with what its look says. */
export function slideName(index: number, { hidden, unseen, unchanged }: SlideMarks): string {
  const said = [...(hidden ? ["発表で飛ばす"] : []), ...(unseen ? ["AI が変更"] : []), ...(unchanged ? ["変更なし"] : [])];
  return `スライド ${index + 1}${said.length ? `（${said.join("、")}）` : ""}`;
}

interface ListMarker extends SlideMarks {
  readonly id: string;
  readonly name: string;
}

/** Which panels the person keeps open beside the slide. */
interface PanelChoices {
  slides: boolean;
  panel: boolean;
}
const PANELS = "panels";

/** ホストや文書の操作を持たず、メニュー・パネル・フォーカスだけを管理する。 */
export class EditorShell {
  readonly header: HTMLElement;
  readonly history: HTMLElement;
  /** The header's part for the file, which only an editor that owns the file adds. */
  readonly file: HTMLElement;
  readonly actions: HTMLElement;
  readonly toolbar: HTMLElement;
  readonly slidePanel: HTMLElement;
  readonly slideActions: HTMLElement;
  /** What adds masters and layouts, in the place of the slide actions. */
  readonly designActions: HTMLElement;
  readonly slideMarkers: HTMLElement;
  readonly workspace: HTMLElement;
  readonly dock: HTMLElement;
  readonly inspector: HTMLElement;
  readonly design: HTMLElement;
  readonly notes: HTMLElement;
  readonly assistant: HTMLElement;
  readonly position: HTMLElement;
  readonly #root: HTMLElement;
  readonly #doc: Document;
  readonly #menus: HTMLDetailsElement[] = [];
  readonly #tabs = new Map<string, { button: HTMLButtonElement; panel: HTMLElement }>();
  readonly #observer?: ResizeObserver;
  #dockHeight?: number;

  get dockHeight(): number {
    return this.#dockHeight ?? this.dock.offsetHeight;
  }
  readonly #slidesToggle: HTMLButtonElement;
  readonly #panelToggle: HTMLButtonElement;
  readonly #markers = new Map<string, { button: HTMLButtonElement; state: string }>();
  #selectSlide?: (index: number) => void;
  /** An arrow key on a marker goes to the slide. Otherwise it only moves among the markers. */
  #arrowsSelect = true;
  #keyboardPeek = false;
  #peekTimer: number | undefined;
  #peekHovered = false;
  #peekSuppressed = false;
  #draggingSlides = false;
  /** The only tab the inspector may show, while a comparison holds it. */
  #lockedTab: string | undefined;
  /** Why the tab is locked, for the controls that cannot be used meanwhile. */
  #lockReason = "";
  /** The tab and whether the inspector was closed when a lock took it, which releasing the lock gives back. */
  #beforeLock: { tab: string; collapsed: boolean } | undefined;
  /** The tab of the slides, while a master or a layout shows. */
  #beforeDesign: string | undefined;
  /** borrowTab opened the inspector, so that ending it closes the inspector again. */
  #borrowed = false;
  /** An agent's change waits for the person to look at it, which the AI tab says, and the button of a closed panel. */
  #unseen = false;
  readonly #listTitle: HTMLElement;
  readonly #slideCount: HTMLElement;
  readonly #choices: ViewChoices;
  readonly #onTab: (() => void) | undefined;
  /** Which panels the person keeps open beside the slide. */
  #kept: PanelChoices;
  #narrow = false;
  #small = false;
  #narrowTimer: number | undefined;
  constructor(
    root: HTMLElement,
    { choices, onDockResize, onTab }: { choices: ViewChoices; onDockResize?: () => void; onTab?: () => void },
  ) {
    this.#root = root;
    this.#doc = root.ownerDocument;
    this.#choices = choices;
    this.#onTab = onTab;
    const kept = choices.read<PanelChoices>(PANELS);
    this.#kept = { slides: kept?.slides !== false, panel: kept?.panel !== false };
    root.dataset.slidesCollapsed = String(!this.#kept.slides);
    root.dataset.inspectorCollapsed = String(!this.#kept.panel);
    delete root.dataset.slidesPeek;
    const el = <K extends keyof HTMLElementTagNameMap>(tag: K, className: string, text = "") => {
      const node = this.#doc.createElement(tag);
      node.className = className;
      node.textContent = text;
      return node;
    };
    this.header = el("header", "pg-header");
    this.file = el("div", "pg-header-file");
    this.history = el("div", "pg-history");
    this.actions = el("div", "pg-header-actions");
    this.#slidesToggle = this.#toggle("sidebarLeft", () => {
      const open = root.dataset.slidesCollapsed === "true";
      this.#setSlidesCollapsed(!open);
      if (!this.#narrow) this.#keep({ slides: open });
    });
    this.#panelToggle = this.#toggle("panel", () => {
      const open = root.dataset.inspectorCollapsed === "true";
      this.#borrowed = false;
      this.#setInspectorCollapsed(!open);
      if (!this.#small) this.#keep({ panel: open });
    });
    this.#slidesToggle.classList.add("pg-slides-toggle");
    this.#panelToggle.classList.add("pg-panel-toggle");
    this.header.append(this.#slidesToggle, this.actions, this.#panelToggle);
    this.slideMarkers = el("nav", "pg-slide-markers");
    this.slideMarkers.tabIndex = 0;
    this.slideMarkers.onclick = (event) => {
      this.#keyboardPeek = event.detail === 0;
      this.#setPeek(true);
    };
    this.slideMarkers.onkeydown = this.#markerKeys;
    this.slideMarkers.addEventListener("scroll", () => this.#markOverflow(), { passive: true });
    this.slidePanel = el("aside", "pg-slide-panel");
    this.slidePanel.id = `pg-slides-${crypto.randomUUID()}`;
    this.#slidesToggle.setAttribute("aria-controls", this.slidePanel.id);
    this.slideMarkers.setAttribute("aria-controls", this.slidePanel.id);
    const slideHead = el("div", "pg-panel-heading");
    this.#listTitle = el("span", "pg-list-title", "スライド");
    this.#slideCount = el("span", "pg-slide-count");
    this.slideActions = el("div", "pg-slide-actions");
    this.designActions = el("div", "pg-slide-actions");
    this.designActions.hidden = true;
    slideHead.append(this.#listTitle, this.#slideCount, this.slideActions, this.designActions);
    this.slidePanel.append(slideHead);
    this.workspace = el("section", "pg-workspace");
    this.workspace.setAttribute("aria-label", "編集キャンバス");
    this.dock = el("div", "pg-dock");
    this.toolbar = el("div", "pg-toolbar");
    this.toolbar.setAttribute("role", "toolbar");
    this.toolbar.setAttribute("aria-label", "挿入ツール");
    this.dock.append(this.toolbar);
    this.workspace.append(this.dock);
    this.inspector = el("aside", "pg-inspector");
    this.inspector.setAttribute("aria-label", "編集パネル");
    this.inspector.id = `pg-inspector-${crypto.randomUUID()}`;
    this.#panelToggle.setAttribute("aria-controls", this.inspector.id);
    const tabs = el("div", "pg-tabs");
    tabs.setAttribute("role", "tablist");
    tabs.setAttribute("aria-label", "編集パネルの切替");
    this.design = el("div", "pg-tab-panel pg-design");
    this.notes = el("div", "pg-tab-panel pg-notes");
    this.assistant = el("div", "pg-tab-panel pg-aside");
    const unique = `pg-${crypto.randomUUID()}`;
    for (const [key, label, panel] of [
      ["design", "デザイン", this.design],
      ["notes", "ノート", this.notes],
      ["ai", "AI", this.assistant],
    ] as const) {
      const button = el("button", "pg-tab", label);
      button.type = "button";
      button.id = `${unique}-${key}-tab`;
      button.setAttribute("role", "tab");
      button.setAttribute("aria-controls", `${unique}-${key}`);
      panel.id = `${unique}-${key}`;
      panel.setAttribute("role", "tabpanel");
      panel.setAttribute("aria-labelledby", button.id);
      button.onclick = () => this.showTab(key);
      button.onkeydown = (event) => {
        if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
        event.preventDefault();
        const keys = [...this.#tabs].flatMap(([key, { button }]) => (button.hidden ? [] : [key])),
          index = keys.indexOf(key),
          next =
            event.key === "Home"
              ? 0
              : event.key === "End"
                ? keys.length - 1
                : (index + (event.key === "ArrowRight" ? 1 : -1) + keys.length) % keys.length;
        this.showTab(keys[next]!);
        this.#tabs.get(keys[next]!)!.button.focus();
      };
      this.#tabs.set(key, { button, panel });
      tabs.append(button);
    }
    this.inspector.append(tabs, this.design, this.notes, this.assistant);
    this.#selectTab("design");
    this.#nameList();
    this.position = el("span", "pg-slide-position");
    this.#doc.addEventListener("pointerdown", this.#outside, true);
    this.#doc.addEventListener("keydown", this.#keys, true);
    this.#doc.addEventListener("pointerover", this.#peekOver);
    this.#doc.addEventListener("pointerout", this.#peekOut);
    this.#doc.addEventListener("dragstart", this.#peekDragStart);
    this.#doc.addEventListener("dragend", this.#peekDragEnd);
    this.#doc.addEventListener("focusout", this.#peekFocusOut);
    this.#doc.defaultView?.addEventListener("blur", this.#dismissPeek);
    const Observer = this.#doc.defaultView?.ResizeObserver;
    if (Observer) {
      let first = true;
      this.#observer = new Observer((entries) => {
        for (const entry of entries) {
          if (entry.target === this.dock) {
            // 入力ごとのoffsetHeight参照はスライド全体の同期レイアウトを発生させる。
            const height = Math.round(entry.borderBoxSize?.[0]?.blockSize ?? this.dock.offsetHeight);
            if (height !== this.#dockHeight) {
              this.#dockHeight = height;
              onDockResize?.();
            }
            const width = entry.borderBoxSize?.[0]?.inlineSize;
            if (width) this.dock.toggleAttribute("data-tight", isTight(width));
          } else if (entry.target === this.slideMarkers) {
            // The markers were hidden while the list was pinned, and the current slide may have changed meanwhile.
            this.#scrollCurrentMarker();
          } else {
            const { width } = entry.contentRect;
            if (width > 0) this.#resized(width, first);
            first &&= width === 0;
            this.#scrollCurrentMarker();
          }
        }
      });
      this.#observer.observe(root);
      this.#observer.observe(this.dock, { box: "border-box" });
      this.#observer.observe(this.slideMarkers);
    }
  }
  /** Shows the slide list as a newly opened document shows it: as the person keeps it, unless the editor is narrow. */
  resetSlides(): void {
    this.#setSlidesCollapsed(this.#narrow || !this.#kept.slides);
  }
  #setSlidesCollapsed(collapsed: boolean): void {
    this.#root.dataset.slidesCollapsed = String(collapsed);
    this.#peekSuppressed = false;
    this.#peekHovered = false;
    this.#keyboardPeek = false;
    this.#setPeek(false);
    if (collapsed && this.slidePanel.contains(this.#doc.activeElement)) this.#focusMarker();
  }
  #setInspectorCollapsed(collapsed: boolean): void {
    this.#root.dataset.inspectorCollapsed = String(collapsed);
    this.#syncToggles();
  }
  /** Remembers what the person chose. What lies over the slide opens and closes for the moment, so it does not count. */
  #keep(choice: Partial<PanelChoices>): void {
    const kept = { ...this.#kept, ...choice };
    if (kept.slides === this.#kept.slides && kept.panel === this.#kept.panel) return;
    this.#kept = kept;
    this.#choices.write(PANELS, kept);
  }
  /**
   * Marks the width for the style sheet, and closes what no longer fits beside the slide. VS Code lays out a webview it
   * shows again at the default iframe size, 300 by 150, for a frame, and that frame must not close the list.
   */
  #resized(width: number, first: boolean): void {
    const view = this.#doc.defaultView;
    const wasNarrow = this.#narrow;
    this.#narrow = isNarrow(width);
    this.#small = isSmall(width);
    this.#root.toggleAttribute("data-narrow", this.#narrow);
    this.#root.toggleAttribute("data-small", this.#small);
    if (first) {
      if (this.#narrow) this.#setSlidesCollapsed(true);
      if (this.#small) {
        this.#setInspectorCollapsed(true);
        // A lock taken before the first layout gives back the panel as a small editor starts, closed.
        if (this.#beforeLock) this.#beforeLock.collapsed = true;
      }
    } else if (this.#narrow !== wasNarrow) {
      view?.clearTimeout(this.#narrowTimer);
      // A closed list that the pointer or the keyboard shows for the moment stays.
      const close = () => {
        if (this.#root.dataset.slidesCollapsed !== "true") this.#setSlidesCollapsed(true);
      };
      this.#narrowTimer = this.#narrow ? view?.setTimeout(close, 250) : undefined;
    }
  }
  #toggle(name: IconName, run: () => void): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.classList.add("pg-icon-button");
    button.append(icon(this.#doc, name));
    button.onclick = run;
    return button;
  }
  /** Says on the AI tab, and on the button of a closed panel, that an agent's change waits for the person to look at it. */
  showUnseen(unseen: boolean): void {
    if (this.#unseen === unseen) return;
    this.#unseen = unseen;
    this.#syncToggles();
  }
  #syncToggles(): void {
    const pinned = this.#root.dataset.slidesCollapsed !== "true";
    this.#slidesToggle.setAttribute("aria-expanded", String(pinned));
    nameIcon(this.#slidesToggle, `${this.#listName}を${pinned ? "閉じる" : "開く"}`);
    this.slideMarkers.setAttribute("aria-expanded", String(pinned || this.#root.dataset.slidesPeek === "true"));
    const open = this.#root.dataset.inspectorCollapsed !== "true";
    const waiting = this.#unseen && !open;
    this.#panelToggle.setAttribute("aria-expanded", String(open));
    this.#panelToggle.toggleAttribute("data-unseen", waiting);
    nameIcon(this.#panelToggle, open ? "右のパネルを閉じる" : `右のパネルを開く${waiting ? "（見ていない AI の変更があります）" : ""}`);
    this.#panelToggle.disabled = this.#lockedTab !== undefined;
    if (this.#lockedTab !== undefined) this.#panelToggle.title = this.#lockReason;
    this.#syncTabs();
  }
  /** The tab that shows needs no dot: its cards say which change waits. */
  #syncTabs(): void {
    for (const [name, { button }] of this.#tabs) {
      const waiting = name === "ai" && this.#unseen && button.getAttribute("aria-selected") !== "true";
      button.disabled = this.#lockedTab !== undefined && name !== this.#lockedTab;
      button.toggleAttribute("data-unseen", waiting);
      if (button.disabled) button.title = this.#lockReason;
      else if (waiting) button.title = "まだ見ていない変更があります";
      else button.removeAttribute("title");
    }
  }
  /** What the closed list shows of each slide, or of each master and layout. */
  updateMarkers(items: readonly ListMarker[], current: number, select: (index: number) => void, arrowsSelect = true): void {
    this.#selectSlide = select;
    this.#arrowsSelect = arrowsSelect;
    const ids = new Set(items.map(({ id }) => id));
    let restoreFocus = false;
    let changed = false;
    for (const [id, marker] of this.#markers) {
      if (ids.has(id)) continue;
      restoreFocus ||= marker.button === this.#doc.activeElement;
      marker.button.remove();
      this.#markers.delete(id);
      changed = true;
    }
    items.forEach(({ id, name, hidden = false, unseen = false, unchanged = false }, index) => {
      let marker = this.#markers.get(id);
      if (!marker) {
        const button = this.#doc.createElement("button");
        button.type = "button";
        button.className = "pg-slide-marker";
        button.dataset.slideId = id;
        button.onclick = () => this.#selectSlide?.(Number(button.dataset.index));
        marker = { button, state: "" };
        this.#markers.set(id, marker);
      }
      const { button } = marker;
      const state = `${index}|${index === current}|${hidden}|${unseen}|${unchanged}|${name}`;
      if (state !== marker.state) {
        marker.state = state;
        button.dataset.index = String(index);
        button.tabIndex = index === current ? 0 : -1;
        button.setAttribute("aria-current", String(index === current));
        nameIcon(button, name);
        button.toggleAttribute("data-hidden", hidden);
        button.toggleAttribute("data-unseen", unseen);
        button.toggleAttribute("data-unchanged", unchanged);
        changed = true;
      }
      if (this.slideMarkers.children[index] !== button) this.slideMarkers.insertBefore(button, this.slideMarkers.children[index] ?? null);
    });
    this.slideMarkers.tabIndex = items.length ? -1 : 0;
    if (changed) this.#scrollCurrentMarker();
    if (restoreFocus) this.#focusMarker();
  }
  #focusMarker(): void {
    (this.slideMarkers.querySelector<HTMLElement>('[aria-current="true"]') ?? this.slideMarkers).focus({ preventScroll: true });
  }
  /**
   * When the markers do not fit, keep the current one in the middle. Kept at the edge it moved toward, it looked as if
   * the selection stopped there, since the markers scrolling past are all alike.
   */
  #scrollCurrentMarker(): void {
    const current = this.slideMarkers.querySelector<HTMLElement>('[aria-current="true"]');
    const height = this.slideMarkers.clientHeight;
    if (!height) return;
    if (current) this.slideMarkers.scrollTop = current.offsetTop + current.offsetHeight / 2 - height / 2;
    this.#markOverflow();
  }
  /** Fade the ends past which more markers are scrolled out of view. */
  #markOverflow(): void {
    const nav = this.slideMarkers;
    const start = nav.scrollTop > 1,
      end = nav.scrollTop + nav.clientHeight < nav.scrollHeight - 1;
    const overflow = start && end ? "both" : start ? "start" : end ? "end" : undefined;
    if (nav.dataset.overflow === overflow) return;
    if (overflow) nav.dataset.overflow = overflow;
    else delete nav.dataset.overflow;
  }
  #markerKeys = (event: KeyboardEvent): void => {
    if (event.isComposing || event.keyCode === 229 || event.ctrlKey || event.metaKey || event.altKey) return;
    if (!["ArrowUp", "ArrowDown", "Home", "End", "Enter", " "].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    this.#keyboardPeek = true;
    const markers = [...this.slideMarkers.querySelectorAll<HTMLButtonElement>("button")];
    const index = markers.indexOf(this.#doc.activeElement as HTMLButtonElement);
    const next =
      event.key === "Home"
        ? 0
        : event.key === "End"
          ? markers.length - 1
          : event.key === "ArrowUp"
            ? Math.max(0, index - 1)
            : event.key === "ArrowDown"
              ? Math.min(markers.length - 1, index + 1)
              : index;
    const pressed = event.key === "Enter" || event.key === " ";
    if (next >= 0) {
      if (pressed || this.#arrowsSelect) this.#selectSlide?.(next);
      markers[next]?.focus({ preventScroll: this.#arrowsSelect });
      if (this.#arrowsSelect) this.#scrollCurrentMarker();
    }
    if (pressed || this.#arrowsSelect) this.#setPeek(true);
    if (pressed)
      this.slidePanel.querySelector<HTMLElement>('nav:not([hidden]) .pg-thumb[aria-current="true"]')?.focus({ preventScroll: true });
  };
  #clearPeekTimer(): void {
    this.#doc.defaultView?.clearTimeout(this.#peekTimer);
    this.#peekTimer = undefined;
  }
  #setPeek(open: boolean): void {
    this.#clearPeekTimer();
    if (open) {
      this.#root.dataset.slidesPeek = "true";
      this.#scrollCurrentMarker();
    } else {
      const wasOpen = this.#root.dataset.slidesPeek === "true";
      delete this.#root.dataset.slidesPeek;
      if (wasOpen && this.#root.dataset.slidesCollapsed === "true" && this.slidePanel.contains(this.#doc.activeElement))
        this.#focusMarker();
    }
    this.#syncToggles();
  }
  #peekContains(target: EventTarget | null): boolean {
    const node = target as Node | null;
    return Boolean(
      node &&
        (this.slideMarkers.contains(node) ||
          this.slidePanel.contains(node) ||
          this.#listPopover()?.contains(node) ||
          (this.#root.contains(node) && (node as Element).closest?.(".pg-context-menu"))),
    );
  }
  /** The popover that a control of the list opened, such as the pictures of the layouts. */
  #listPopover(): HTMLElement | undefined {
    return openPopovers(this.#root).find(({ opener }) => this.slidePanel.contains(opener))?.element;
  }
  #schedulePeekClose(): void {
    this.#clearPeekTimer();
    if (this.#root.dataset.slidesPeek !== "true" || this.#peekHovered || this.#draggingSlides) return;
    // マーカーと一覧の間の余白を横切れるようにし、キーボード操作やメニューを中断しない。
    this.#peekTimer = this.#doc.defaultView?.setTimeout(() => {
      if (this.#keyboardPeek && this.#peekContains(this.#doc.activeElement)) return;
      if (this.#listPopover() || this.#root.querySelector(".pg-context-menu, .pg-slide-panel details[open]")) return;
      this.#setPeek(false);
    }, 180);
  }
  #peekOver = (event: PointerEvent): void => {
    if (event.pointerType === "touch") return;
    this.#keyboardPeek = false;
    if (!this.#peekContains(event.relatedTarget)) this.#peekSuppressed = false;
    if (
      !this.#peekSuppressed &&
      this.#root.dataset.slidesPeek !== "true" &&
      !event.buttons &&
      this.#root.dataset.slidesCollapsed === "true" &&
      this.slideMarkers.contains(event.target as Node)
    )
      this.#setPeek(true);
    if (this.#root.dataset.slidesPeek !== "true") return;
    this.#peekHovered = this.#peekContains(event.target);
    this.#schedulePeekClose();
  };
  #peekOut = (event: PointerEvent): void => {
    if (event.pointerType === "touch") return;
    if (!this.slideMarkers.contains(event.relatedTarget as Node | null)) this.#peekSuppressed = false;
    this.#peekHovered = this.#peekContains(event.relatedTarget);
    this.#schedulePeekClose();
  };
  #peekDragStart = (event: DragEvent): void => {
    if (!this.slidePanel.contains(event.target as Node)) return;
    this.#draggingSlides = true;
    this.#clearPeekTimer();
  };
  #peekDragEnd = (event: DragEvent): void => {
    if (!this.#draggingSlides) return;
    this.#draggingSlides = false;
    this.#peekHovered = this.#peekContains(this.#doc.elementFromPoint(event.clientX, event.clientY));
    this.#schedulePeekClose();
  };
  #peekFocusOut = (): void => {
    if (this.#keyboardPeek) this.#schedulePeekClose();
  };
  #dismissPeek = (): void => this.#setPeek(false);
  /**
   * A button that opens a menu, and the panel of the menu. With keepOpen the menu stays open when an item is pressed, to
   * press several in a row. A press outside it and Esc close it. With chevron the button also has the sign of a menu.
   */
  menu(
    parent: HTMLElement,
    label: string,
    name: IconName,
    { iconOnly = false, keepOpen = false, chevron = false }: { iconOnly?: boolean; keepOpen?: boolean; chevron?: boolean } = {},
  ): HTMLElement {
    const details = this.#doc.createElement("details");
    details.className = "pg-menu";
    details.dataset.commandMenu = label;
    const summary = this.#doc.createElement("summary");
    nameIcon(summary, label);
    summary.append(icon(this.#doc, name));
    if (!iconOnly) {
      const span = this.#doc.createElement("span");
      span.className = "pg-button-label";
      span.textContent = label;
      summary.append(span);
      if (chevron) {
        const sign = strokeIcon(this.#doc, paths.chevronDown, 12);
        sign.classList.add("pg-menu-sign");
        summary.append(sign);
      }
    } else summary.classList.add("pg-icon-button");
    const panel = this.#doc.createElement("div");
    panel.className = "pg-menu-panel";
    panel.id = `pg-menu-${crypto.randomUUID()}`;
    summary.setAttribute("aria-controls", panel.id);
    details.append(summary, panel);
    parent.append(details);
    this.#menus.push(details);
    details.addEventListener("focusout", (event) => {
      if (event.relatedTarget && !details.contains(event.relatedTarget as Node)) details.open = false;
    });
    summary.setAttribute("aria-expanded", "false");
    details.addEventListener("toggle", () => {
      summary.setAttribute("aria-expanded", String(details.open));
      if (details.open) for (const other of this.#menus) if (other !== details) other.open = false;
    });
    panel.addEventListener("click", (event) => {
      if (!keepOpen && (event.target as Element).closest("button")) {
        details.open = false;
        if (panel.contains(this.#doc.activeElement) && !focusText(summary)) summary.focus();
      }
    });
    return panel;
  }
  /** The heading of the list: how many slides the document has, or how many of several are selected. */
  showSlideCount(slides: number, selected: number): void {
    if (this.#beforeDesign !== undefined) this.#showListTitle("マスターとレイアウト");
    else if (selected > 1) this.#showListTitle(`${selected}枚を選択中`);
    else this.#showListTitle("スライド", String(slides));
  }
  #showListTitle(title: string, count = ""): void {
    setText(this.#listTitle, title);
    setText(this.#slideCount, count);
  }
  /** The tab the inspector shows. */
  get tab(): string {
    for (const [name, { button }] of this.#tabs) if (button.getAttribute("aria-selected") === "true") return name;
    return "design";
  }
  /** The tab that the person chose for the slides, which a lock and the masters give back. */
  get chosenTab(): string {
    return this.#beforeLock?.tab ?? this.#beforeDesign ?? this.tab;
  }
  /** Shows the tab that the person had chosen when the document was open before, and leaves the inspector open or closed. */
  restoreTab(key: unknown): void {
    if (typeof key === "string" && this.#tabs.has(key)) this.#selectTab(key);
  }
  /**
   * Shows what is there for masters and layouts in place of that for slides: their list, and the one tab that they have.
   * The slides get back the tab that they had.
   */
  showDesign(on: boolean): void {
    if (on === (this.#beforeDesign !== undefined)) return;
    const before = this.#beforeDesign;
    this.#beforeDesign = on ? this.tab : undefined;
    this.slideActions.hidden = on;
    this.designActions.hidden = !on;
    for (const [key, { button }] of this.#tabs) button.hidden = on && key !== "design";
    this.#selectTab(before ?? "design");
    this.#nameList();
  }
  get #listName(): string {
    return this.#beforeDesign === undefined ? "スライド一覧" : "マスターとレイアウトの一覧";
  }
  #nameList(): void {
    this.slidePanel.setAttribute("aria-label", this.#listName);
    this.slideMarkers.setAttribute("aria-label", this.#beforeDesign === undefined ? "スライドの移動" : "マスターとレイアウトの移動");
    this.#syncToggles();
  }
  /**
   * Keeps the inspector on one tab, as while the person compares a change of an agent with the document. The other tabs
   * say why they cannot be used. Pass null to release them, which shows the tab from before the lock and opens or
   * closes the inspector as it was then. With open false the inspector closes instead, for a comparison narrow enough to
   * carry its own controls, and a release with open false leaves it closed, so that it never covers the slide after it.
   */
  lockTab(key: string | null, reason = "", { open = true }: { open?: boolean } = {}): void {
    if (key !== null) this.#beforeLock ??= { tab: this.tab, collapsed: this.#root.dataset.inspectorCollapsed === "true" };
    this.#lockedTab = key ?? undefined;
    this.#lockReason = reason;
    if (key !== null) {
      if (open) this.#selectTab(key);
      this.#setInspectorCollapsed(!open);
    }
    const before = key === null ? this.#beforeLock : undefined;
    if (before) {
      this.#beforeLock = undefined;
      this.#selectTab(before.tab);
      this.#setInspectorCollapsed(before.collapsed || !open);
    }
    this.#syncToggles();
  }
  /**
   * Shows a tab for as long as something in it is shown, such as a found word, and null ends that. In a small window the
   * inspector covers the slide, so one that this opened closes again.
   */
  borrowTab(key: string | null): void {
    if (key === null) {
      if (this.#borrowed && this.#small) this.#setInspectorCollapsed(true);
      this.#borrowed = false;
      return;
    }
    const borrowed = this.#borrowed || this.#root.dataset.inspectorCollapsed === "true";
    this.showTab(key);
    this.#borrowed = borrowed;
  }
  showTab(key: string): void {
    if ((this.#lockedTab !== undefined && key !== this.#lockedTab) || this.#tabs.get(key)?.button.hidden) return;
    this.#borrowed = false;
    this.#setInspectorCollapsed(false);
    if (!this.#small && this.#lockedTab === undefined) this.#keep({ panel: true });
    this.#selectTab(key);
    this.#onTab?.();
  }
  /** Shows a tab's panel without opening or closing the inspector. */
  #selectTab(key: string): void {
    for (const [name, { button, panel }] of this.#tabs) {
      const active = name === key;
      button.setAttribute("aria-selected", String(active));
      button.tabIndex = active ? 0 : -1;
      panel.hidden = !active;
    }
    this.#syncTabs();
  }
  #outside = (event: Event) => {
    if (this.#root.dataset.slidesPeek === "true" && !this.#peekContains(event.target)) this.#setPeek(false);
    for (const menu of this.#menus) if (!menu.contains(event.target as Node)) menu.open = false;
  };
  #keys = (event: KeyboardEvent) => {
    if (!event.isComposing && this.#root.dataset.slidesPeek === "true" && this.#peekContains(event.target)) this.#keyboardPeek = true;
    const menu = this.#menus.find((m) => m.open);
    if (
      event.key === "Escape" &&
      !event.isComposing &&
      event.keyCode !== 229 &&
      this.#root.dataset.slidesPeek === "true" &&
      this.#root.contains(event.target as Node) &&
      !menu?.contains(event.target as Node) &&
      !(event.target as Element).closest?.(".pg-context-menu, .pg-popover, dialog")
    ) {
      event.preventDefault();
      event.stopPropagation();
      this.#peekSuppressed = true;
      this.#setPeek(false);
      return;
    }
    if (!menu?.contains(event.target as Node)) return;
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      menu.open = false;
      const summary = menu.querySelector("summary")!;
      if (!focusText(summary)) summary.focus();
      return;
    }
    if (!["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key) || (event.target as Element)?.matches("input,textarea,select")) return;
    const controls = [...menu.querySelectorAll<HTMLElement>("button:not(:disabled):not([hidden]),input,select")];
    if (!controls.length) return;
    event.preventDefault();
    event.stopPropagation();
    const current = controls.indexOf(this.#doc.activeElement as HTMLElement),
      next =
        event.key === "Home"
          ? 0
          : event.key === "End"
            ? controls.length - 1
            : (current + (event.key === "ArrowDown" ? 1 : -1) + controls.length) % controls.length;
    controls[next]!.focus();
  };
  dispose(): void {
    this.#clearPeekTimer();
    delete this.#root.dataset.slidesPeek;
    this.#observer?.disconnect();
    this.#doc.removeEventListener("pointerdown", this.#outside, true);
    this.#doc.removeEventListener("keydown", this.#keys, true);
    this.#doc.removeEventListener("pointerover", this.#peekOver);
    this.#doc.removeEventListener("pointerout", this.#peekOut);
    this.#doc.removeEventListener("dragstart", this.#peekDragStart);
    this.#doc.removeEventListener("dragend", this.#peekDragEnd);
    this.#doc.removeEventListener("focusout", this.#peekFocusOut);
    this.#doc.defaultView?.removeEventListener("blur", this.#dismissPeek);
    this.#doc.defaultView?.clearTimeout(this.#narrowTimer);
  }
}

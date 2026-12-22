import { strokeIcon } from "./icon-controls.ts";

const paths = {
  menu: "M4 6h16M4 12h16M4 18h16",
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
  arrange: "M5 3v18M8 5h12v4H8zM8 14h8v4H8z",
  edit: "m4 16 11-11 4 4L8 20H4zM13 7l4 4",
  more: "M5 12h.01M12 12h.01M19 12h.01",
  brush: "M4 4h13v5H4zM17 6h3v6h-9v3M9 15h4v6H9z",
  view: "M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12zM12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6z",
} as const;
export type IconName = keyof typeof paths;
export function icon(doc: Document, name: IconName): SVGSVGElement {
  return strokeIcon(doc, paths[name], 18);
}
export function decorateButton(button: HTMLButtonElement, name: IconName, label?: string): void {
  const full = button.textContent ?? "";
  button.setAttribute("aria-label", full);
  button.title ||= full;
  const text = button.ownerDocument.createElement("span");
  text.className = "pg-button-label";
  text.textContent = label ?? full;
  button.prepend(icon(button.ownerDocument, name));
  for (const node of [...button.childNodes]) if (node.nodeType === 3) node.remove();
  button.append(text);
  if (label === undefined) button.classList.add("pg-icon-button");
}

/** ホストや文書の操作を持たず、メニュー・パネル・フォーカスだけを管理する。 */
export class EditorShell {
  readonly header: HTMLElement;
  readonly history: HTMLElement;
  readonly file: HTMLElement;
  readonly name: HTMLElement;
  readonly actions: HTMLElement;
  readonly toolbar: HTMLElement;
  readonly slidePanel: HTMLElement;
  readonly slideActions: HTMLElement;
  readonly slideMarkers: HTMLElement;
  readonly workspace: HTMLElement;
  readonly dock: HTMLElement;
  readonly inspector: HTMLElement;
  readonly design: HTMLElement;
  readonly notes: HTMLElement;
  readonly assistant: HTMLElement;
  readonly context: HTMLElement;
  readonly count: HTMLElement;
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
  readonly #markers = new Map<string, { button: HTMLButtonElement; state: string }>();
  #selectSlide?: (index: number) => void;
  #keyboardPeek = false;
  #peekTimer: number | undefined;
  #peekHovered = false;
  #peekSuppressed = false;
  #draggingSlides = false;
  /** The only tab the inspector may show, while a review holds it. */
  #lockedTab: string | undefined;
  /** The tab and whether the inspector was closed when a lock took it, which releasing the lock gives back. */
  #beforeLock: { tab: string; collapsed: boolean } | undefined;
  readonly #designOnly: boolean;
  /** Matches where style.css lays a pinned list over the slide and the menus. */
  readonly #narrow: MediaQueryList | undefined;
  #narrowTimer: number | undefined;
  constructor(root: HTMLElement, title: string, designOnly = false, onDockResize?: () => void) {
    this.#root = root;
    this.#doc = root.ownerDocument;
    this.#designOnly = designOnly;
    this.#narrow = this.#doc.defaultView?.matchMedia?.("(max-width: 900px)");
    this.#narrow?.addEventListener("change", this.#narrowed);
    root.dataset.slidesCollapsed = String(designOnly || this.#narrow?.matches === true);
    delete root.dataset.slidesPeek;
    const el = <K extends keyof HTMLElementTagNameMap>(tag: K, className: string, text = "") => {
      const node = this.#doc.createElement(tag);
      node.className = className;
      node.textContent = text;
      return node;
    };
    this.header = el("header", "pg-header");
    const name = el("div", "pg-document-title", title);
    this.name = name;
    this.file = el("div", "pg-file-actions");
    name.title = title;
    this.history = el("div", "pg-history");
    this.actions = el("div", "pg-header-actions");
    this.header.append(name, this.file, this.history, this.actions);
    this.#slidesToggle = el("button", "pg-slide-pin", "一覧を固定");
    this.#slidesToggle.type = "button";
    this.#slidesToggle.dataset.panelToggle = "slidesCollapsed";
    decorateButton(this.#slidesToggle, "sidebarLeft");
    this.#slidesToggle.onclick = (event) => {
      const pin = root.dataset.slidesCollapsed === "true";
      root.dataset.slidesCollapsed = String(!pin);
      this.#keyboardPeek = event.detail === 0;
      this.#setPeek(!pin);
    };
    this.slideMarkers = el("nav", "pg-slide-markers");
    this.slideMarkers.setAttribute("aria-label", "スライドの移動");
    this.slideMarkers.tabIndex = 0;
    this.slideMarkers.onclick = (event) => {
      this.#keyboardPeek = event.detail === 0;
      this.#setPeek(true);
    };
    this.slideMarkers.onkeydown = this.#markerKeys;
    this.slideMarkers.addEventListener("scroll", () => this.#markOverflow(), { passive: true });
    this.slidePanel = el("aside", "pg-slide-panel");
    this.slidePanel.setAttribute("aria-label", "スライド一覧");
    this.slidePanel.id = `pg-slides-${crypto.randomUUID()}`;
    this.#slidesToggle.setAttribute("aria-controls", this.slidePanel.id);
    this.slideMarkers.setAttribute("aria-controls", this.slidePanel.id);
    const slideHead = el("div", "pg-panel-heading");
    this.count = el("span", "pg-slide-count", "スライド");
    this.slideActions = el("div", "pg-slide-actions");
    slideHead.append(this.count, this.#slidesToggle);
    this.slidePanel.append(slideHead, this.slideActions);
    this.workspace = el("section", "pg-workspace");
    this.workspace.setAttribute("aria-label", "編集キャンバス");
    this.dock = el("div", "pg-dock");
    this.toolbar = el("div", "pg-toolbar");
    this.toolbar.setAttribute("role", "toolbar");
    this.toolbar.setAttribute("aria-label", "挿入ツール");
    this.dock.append(this.toolbar);
    this.workspace.append(this.dock, this.slideMarkers);
    this.inspector = el("aside", "pg-inspector");
    this.inspector.setAttribute("aria-label", "編集パネル");
    const tabs = el("div", "pg-tabs");
    tabs.setAttribute("role", "tablist");
    tabs.setAttribute("aria-label", "編集パネルの切替");
    this.design = el("div", "pg-tab-panel");
    this.notes = el("div", "pg-tab-panel pg-notes");
    this.assistant = el("div", "pg-tab-panel pg-aside");
    const unique = `pg-${crypto.randomUUID()}`;
    for (const [key, label, panel] of [
      ["design", "デザイン", this.design],
      ["notes", "ノート", this.notes],
      ["ai", "AI", this.assistant],
    ] as const) {
      if (designOnly && key !== "design") {
        panel.hidden = true;
        continue;
      }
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
        const keys = [...this.#tabs.keys()],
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
    this.context = el("div", "pg-context-title", "スライド");
    this.design.append(this.context);
    this.inspector.append(tabs, this.design, this.notes, this.assistant);
    this.showTab("design");
    this.actions.append(this.toggle("プロパティの表示切替", "panel", "inspectorCollapsed"));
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
          } else if (entry.target === this.slideMarkers) {
            // The markers were hidden while the list was pinned, and the current slide may have changed meanwhile.
            this.#scrollCurrentMarker();
          } else {
            if (first && entry.contentRect.width > 0) {
              first = false;
              if (entry.contentRect.width < 640) {
                root.dataset.inspectorCollapsed = "true";
                // A lock taken before the first layout gives back the panel as a narrow editor starts, closed.
                if (this.#beforeLock) this.#beforeLock.collapsed = true;
              }
              this.syncToggles();
            }
            this.#scrollCurrentMarker();
          }
        }
      });
      this.#observer.observe(root);
      if (!designOnly) {
        this.#observer.observe(this.dock, { box: "border-box" });
        this.#observer.observe(this.slideMarkers);
      }
    }
  }
  /** Shows the slide list as a newly opened document shows it: pinned, unless the window is narrow. */
  resetSlides(): void {
    this.#setSlidesCollapsed(this.#designOnly || this.#narrow?.matches === true);
  }
  #setSlidesCollapsed(collapsed: boolean): void {
    this.#root.dataset.slidesCollapsed = String(collapsed);
    this.#peekSuppressed = false;
    this.#peekHovered = false;
    this.#keyboardPeek = false;
    this.#setPeek(false);
    if (collapsed && this.slidePanel.contains(this.#doc.activeElement)) this.#focusMarker();
  }
  /**
   * Unpins the list when the window stays narrow. VS Code lays out a webview it shows again at the default iframe size,
   * 300 by 150, for a frame, and that frame must not unpin the list.
   */
  #narrowed = (event: MediaQueryListEvent): void => {
    const view = this.#doc.defaultView;
    view?.clearTimeout(this.#narrowTimer);
    this.#narrowTimer = event.matches ? view?.setTimeout(() => this.#setSlidesCollapsed(true), 250) : undefined;
  };
  private toggle(label: string, name: IconName, key: string): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.dataset.panelToggle = key;
    button.setAttribute("aria-expanded", "true");
    decorateButton(button, name);
    button.onclick = () => {
      this.#root.dataset[key] = String(this.#root.dataset[key] !== "true");
      this.syncToggles();
    };
    return button;
  }
  private syncToggles(): void {
    for (const button of this.header.querySelectorAll<HTMLElement>("[data-panel-toggle]"))
      button.setAttribute("aria-expanded", String(this.#root.dataset[button.dataset.panelToggle!] !== "true"));
    const pinned = this.#root.dataset.slidesCollapsed !== "true";
    const expanded = pinned || this.#root.dataset.slidesPeek === "true";
    this.#slidesToggle.setAttribute("aria-pressed", String(pinned));
    this.#slidesToggle.setAttribute("aria-expanded", String(expanded));
    this.#slidesToggle.title = pinned ? "一覧の固定を解除" : "一覧を固定";
    this.#slidesToggle.setAttribute("aria-label", this.#slidesToggle.title);
    this.slideMarkers.setAttribute("aria-expanded", String(expanded));
  }
  updateSlideMarkers(slides: readonly { id: string; hidden?: boolean }[], current: number, select: (index: number) => void): void {
    this.#selectSlide = select;
    const ids = new Set(slides.map((slide) => slide.id));
    let restoreFocus = false;
    let changed = false;
    for (const [id, marker] of this.#markers) {
      if (ids.has(id)) continue;
      restoreFocus ||= marker.button === this.#doc.activeElement;
      marker.button.remove();
      this.#markers.delete(id);
      changed = true;
    }
    slides.forEach((slide, index) => {
      let marker = this.#markers.get(slide.id);
      if (!marker) {
        const button = this.#doc.createElement("button");
        button.type = "button";
        button.className = "pg-slide-marker";
        button.dataset.slideId = slide.id;
        button.onclick = () => this.#selectSlide?.(Number(button.dataset.index));
        marker = { button, state: "" };
        this.#markers.set(slide.id, marker);
      }
      const { button } = marker;
      const state = `${index}|${index === current}|${!!slide.hidden}`;
      if (state !== marker.state) {
        marker.state = state;
        button.dataset.index = String(index);
        button.tabIndex = index === current ? 0 : -1;
        button.setAttribute("aria-current", String(index === current));
        button.setAttribute("aria-label", `スライド ${index + 1}${slide.hidden ? "（非表示）" : ""}`);
        button.title = button.getAttribute("aria-label")!;
        button.toggleAttribute("data-hidden", !!slide.hidden);
        changed = true;
      }
      if (this.slideMarkers.children[index] !== button) this.slideMarkers.insertBefore(button, this.slideMarkers.children[index] ?? null);
    });
    this.slideMarkers.tabIndex = slides.length ? -1 : 0;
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
    if (next >= 0) {
      this.#selectSlide?.(next);
      markers[next]?.focus({ preventScroll: true });
      this.#scrollCurrentMarker();
    }
    this.#setPeek(true);
    if (event.key === "Enter" || event.key === " ") this.#slidesToggle.focus({ preventScroll: true });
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
    this.syncToggles();
  }
  #peekContains(target: EventTarget | null): boolean {
    const node = target as Node | null;
    return Boolean(
      node &&
        (this.slideMarkers.contains(node) ||
          this.slidePanel.contains(node) ||
          (this.#root.contains(node) && (node as Element).closest?.(".pg-context-menu"))),
    );
  }
  #schedulePeekClose(): void {
    this.#clearPeekTimer();
    if (this.#root.dataset.slidesPeek !== "true" || this.#peekHovered || this.#draggingSlides) return;
    // マーカーと一覧の間の余白を横切れるようにし、キーボード操作やメニューを中断しない。
    this.#peekTimer = this.#doc.defaultView?.setTimeout(() => {
      if (this.#keyboardPeek && this.#peekContains(this.#doc.activeElement)) return;
      if (this.#root.querySelector(".pg-context-menu, .pg-slide-panel details[open]")) return;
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
  /** keepOpen は項目を続けて切り替えるメニュー用で、項目を押しても閉じない。外側のクリックとEscでは閉じる。 */
  menu(parent: HTMLElement, label: string, name: IconName, iconOnly = false, keepOpen = false): HTMLElement {
    const details = this.#doc.createElement("details");
    details.className = "pg-menu";
    details.dataset.commandMenu = label;
    const summary = this.#doc.createElement("summary");
    summary.setAttribute("aria-label", label);
    summary.title = label;
    summary.append(icon(this.#doc, name));
    if (!iconOnly) {
      const span = this.#doc.createElement("span");
      span.textContent = label;
      summary.append(span);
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
        if (panel.contains(this.#doc.activeElement)) summary.focus();
      }
    });
    return panel;
  }
  /** The tab the inspector shows. */
  get tab(): string {
    for (const [name, { button }] of this.#tabs) if (button.getAttribute("aria-selected") === "true") return name;
    return "design";
  }
  /**
   * Keeps the inspector on one tab, as a review does while the user decides on a proposal (U2, R13). The other tabs
   * say why they cannot be used. Pass null to release them, which shows the tab from before the lock and opens or
   * closes the inspector as it was then. With open false the inspector closes instead, for a review narrow enough to
   * carry its own controls, and a release with open false leaves it closed, so that it never covers the slide after
   * the decision.
   */
  lockTab(key: string | null, reason = "", { open = true }: { open?: boolean } = {}): void {
    if (key !== null) this.#beforeLock ??= { tab: this.tab, collapsed: this.#root.dataset.inspectorCollapsed === "true" };
    this.#lockedTab = key ?? undefined;
    if (key !== null && open) this.showTab(key);
    if (key !== null && !open) {
      this.#root.dataset.inspectorCollapsed = "true";
      this.syncToggles();
    }
    const before = key === null ? this.#beforeLock : undefined;
    if (before) {
      this.#beforeLock = undefined;
      this.#selectTab(before.tab);
      this.#root.dataset.inspectorCollapsed = String(before.collapsed || !open);
      this.syncToggles();
    }
    for (const [name, { button }] of this.#tabs) {
      const disabled = key !== null && name !== key;
      button.disabled = disabled;
      if (disabled) button.title = reason;
      else button.removeAttribute("title");
    }
    for (const button of this.header.querySelectorAll<HTMLButtonElement>('[data-panel-toggle="inspectorCollapsed"]')) {
      button.disabled = key !== null;
      // The toggle's own tooltip names it, as decorateButton gave it.
      button.title = key !== null ? reason : (button.getAttribute("aria-label") ?? "");
    }
  }
  /** The count a tab carries, such as the proposals waiting in the AI tab (right panel, item 5). 0 takes it away. */
  setTabCount(key: string, count: number, label: string): void {
    const tab = this.#tabs.get(key);
    if (!tab) return;
    tab.button.querySelector(".pg-tab-count")?.remove();
    if (count <= 0) return;
    const badge = this.#doc.createElement("span");
    badge.className = "pg-tab-count";
    badge.textContent = String(count);
    badge.setAttribute("aria-label", `${label} ${count} 件`);
    tab.button.append(badge);
  }
  showTab(key: string): void {
    if (this.#lockedTab !== undefined && key !== this.#lockedTab) return;
    this.#root.dataset.inspectorCollapsed = "false";
    this.syncToggles();
    this.#selectTab(key);
  }
  /** Shows a tab's panel without opening or closing the inspector. */
  #selectTab(key: string): void {
    for (const [name, { button, panel }] of this.#tabs) {
      const active = name === key;
      button.setAttribute("aria-selected", String(active));
      button.tabIndex = active ? 0 : -1;
      panel.hidden = !active;
    }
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
      !(event.target as Element).closest?.(".pg-context-menu, dialog")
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
      menu.querySelector("summary")!.focus();
      return;
    }
    if ((event.target as Element).closest(".pg-shape-gallery")) return;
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
    this.#narrow?.removeEventListener("change", this.#narrowed);
    this.#doc.defaultView?.clearTimeout(this.#narrowTimer);
  }
}

// The parts at the top of the format panel. A host can put them elsewhere in its own layout, also around a SlideCanvas alone.

/** What is edited, from the widest to the narrowest: the document, the slide that shows, what is selected, or its text. */
export type InspectorScope = "document" | "slide" | "element" | "text";
export interface InspectorScopeItem {
  readonly scope: InspectorScope;
  readonly label: string;
  /** The element, where the path goes through groups. */
  readonly elementId?: string;
  /** What the panel shows the settings of. */
  readonly current?: boolean;
}

/** The path to what is edited, such as 文書 › スライド3 › 図形. A press goes to the settings of a wider one. */
export class InspectorScopeBar {
  readonly element: HTMLElement;
  readonly #onSelect: (item: InspectorScopeItem) => void;
  readonly #list: HTMLElement;
  #shown = "";
  constructor(doc: Document, onSelect: (item: InspectorScopeItem) => void) {
    this.#onSelect = onSelect;
    this.element = doc.createElement("nav");
    this.element.className = "pg-scope-bar";
    this.element.setAttribute("aria-label", "編集の対象");
    this.#list = doc.createElement("ol");
    this.element.append(this.#list);
    const Observer = doc.defaultView?.ResizeObserver;
    if (Observer) new Observer(() => this.#shorten()).observe(this.element);
  }
  update(items: readonly InspectorScopeItem[]): void {
    const shown = JSON.stringify(items);
    if (shown === this.#shown) return;
    this.#shown = shown;
    const doc = this.element.ownerDocument;
    this.#list.replaceChildren(
      ...items.map((item, index) => {
        const entry = doc.createElement("li");
        const button = doc.createElement("button");
        button.type = "button";
        button.className = "pg-scope";
        button.textContent = button.dataset.label = item.label;
        button.dataset.scope = item.scope;
        button.title = `${item.label}の設定`;
        if (item.current) button.setAttribute("aria-current", "page");
        button.onclick = () => this.#onSelect(item);
        if (index) {
          const separator = doc.createElement("span");
          separator.className = "pg-scope-separator";
          separator.setAttribute("aria-hidden", "true");
          separator.textContent = "›";
          entry.append(separator);
        }
        entry.append(button);
        return entry;
      }),
    );
    // The widths need the layout, which the browser makes for this frame anyway.
    doc.defaultView?.requestAnimationFrame(() => this.#shorten());
  }
  /** Shortens the path to 「…」 from the left until it fits. */
  #shorten(): void {
    const buttons = [...this.#list.querySelectorAll<HTMLButtonElement>("button")];
    for (const button of buttons) {
      button.textContent = button.dataset.label!;
      button.removeAttribute("aria-label");
    }
    for (const button of buttons.slice(0, -1)) {
      if (this.#list.scrollWidth <= this.element.clientWidth) return;
      button.textContent = "…";
      button.setAttribute("aria-label", button.dataset.label!);
    }
  }
}

export interface InspectorIssue {
  /** Tells the issue from the others after a redraw. */
  readonly key: string;
  readonly severity: "error" | "warning";
  readonly message: string;
  readonly elementId?: string;
  readonly actions: readonly { readonly label: string; run(): void }[];
}

/** One line for a problem, such as text that overflows, with what corrects it. A button shows the others. */
export class InspectorIssues {
  readonly element: HTMLElement;
  #issues: readonly InspectorIssue[] = [];
  /** The person opened the list of all of them. */
  #open = false;
  constructor(doc: Document) {
    this.element = doc.createElement("div");
    this.element.className = "pg-issues";
    this.element.setAttribute("role", "status");
    this.element.setAttribute("aria-label", "問題");
    this.element.hidden = true;
  }
  update(issues: readonly InspectorIssue[]): void {
    this.#issues = issues;
    if (issues.length < 2) this.#open = false;
    this.#draw();
  }
  #draw(): void {
    const doc = this.element.ownerDocument;
    const issues = this.#issues;
    const button = (label: string, run: () => void) => {
      const node = doc.createElement("button");
      node.type = "button";
      node.className = "pg-issue-action";
      node.textContent = label;
      node.onclick = run;
      return node;
    };
    const rows: HTMLElement[] = (this.#open ? issues : issues.slice(0, 1)).map((issue) => {
      const row = doc.createElement("div");
      row.className = "pg-issue";
      row.dataset.severity = issue.severity;
      row.dataset.issue = issue.key;
      const text = doc.createElement("span");
      text.className = "pg-issue-message";
      text.textContent = issue.message;
      const actions = doc.createElement("span");
      actions.className = "pg-issue-actions";
      actions.append(...issue.actions.map(({ label, run }) => button(label, run)));
      row.append(text, actions);
      return row;
    });
    if (issues.length > 1) {
      const others = button(this.#open ? "1件だけ出す" : `ほか${issues.length - 1}件`, () => {
        this.#open = !this.#open;
        this.#draw();
      });
      others.classList.add("pg-issues-others");
      others.setAttribute("aria-expanded", String(this.#open));
      rows.push(others);
    }
    const focused = !!doc.activeElement && this.element.querySelector(".pg-issues-others") === doc.activeElement;
    this.element.replaceChildren(...rows);
    this.element.hidden = !issues.length;
    if (focused) this.element.querySelector<HTMLElement>(".pg-issues-others")?.focus({ preventScroll: true });
  }
}

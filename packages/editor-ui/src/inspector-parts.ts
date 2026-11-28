// 書式パネルを構成する部品。StandardEditor はこれらを組み合わせて使う。ホストは個別に取り出し、
// 自分の画面構成に合わせて別の場所へ置ける（SlideCanvas と組み合わせて独自のパネルを作る場合も同じ部品を使う）。

/** 編集の対象の範囲。文書全体・表示中のスライド・選択した要素・編集中の文字の順に狭くなる。 */
export type InspectorScope = "document" | "slide" | "element" | "text";
export interface InspectorScopeItem {
  scope: InspectorScope;
  label: string;
}

/**
 * 編集の対象を「文書 › スライド3 › 図形 › 選択中の文字」のように示す階層。
 * 現在より広い範囲を押すと、その範囲の設定へ切り替える。
 */
export class InspectorScopeBar {
  readonly element: HTMLElement;
  #onSelect: (scope: InspectorScope) => void;
  constructor(doc: Document, onSelect: (scope: InspectorScope) => void) {
    this.#onSelect = onSelect;
    this.element = doc.createElement("nav");
    this.element.className = "pg-scope-bar";
    this.element.setAttribute("aria-label", "編集の対象");
  }
  update(items: readonly InspectorScopeItem[], current: InspectorScope): void {
    const doc = this.element.ownerDocument;
    const list = doc.createElement("ol");
    for (const [index, item] of items.entries()) {
      const entry = doc.createElement("li");
      const button = doc.createElement("button");
      button.type = "button";
      button.className = "pg-scope";
      button.textContent = item.label;
      button.dataset.scope = item.scope;
      button.title = `${item.label}の設定`;
      if (item.scope === current) button.setAttribute("aria-current", "page");
      button.onclick = () => this.#onSelect(item.scope);
      entry.append(button);
      if (index < items.length - 1) {
        const separator = doc.createElement("span");
        separator.className = "pg-scope-separator";
        separator.setAttribute("aria-hidden", "true");
        separator.textContent = "›";
        entry.append(separator);
      }
      list.append(entry);
    }
    this.element.replaceChildren(list);
  }
}

export interface InspectorTab {
  id: string;
  label: string;
}

/**
 * 書式を種類ごとに分けるタブ。閉じたタブの欄もDOMに残し（hidden）、入力要素と変更の処理は共通にする。
 * 矢印キー・Home/Endで切り替える。
 */
export class InspectorTabs {
  readonly element: HTMLElement;
  readonly #list: HTMLElement;
  readonly #panels = new Map<string, { button: HTMLButtonElement; panel: HTMLElement }>();
  #active = "";
  #onChange: ((id: string) => void) | undefined;
  constructor(doc: Document, onChange?: (id: string) => void) {
    this.#onChange = onChange;
    this.element = doc.createElement("div");
    this.element.className = "pg-inspector-tabs";
    this.#list = doc.createElement("div");
    this.#list.className = "pg-inspector-tablist";
    this.#list.setAttribute("role", "tablist");
    this.#list.setAttribute("aria-label", "書式の種類");
    this.element.append(this.#list);
  }
  get active(): string {
    return this.#active;
  }
  /** タブを作り直し、各タブの中身を入れる要素を返す。activeがなければ先頭を開く。 */
  setTabs(tabs: readonly InspectorTab[], active?: string): Record<string, HTMLElement> {
    const doc = this.element.ownerDocument;
    for (const { panel } of this.#panels.values()) panel.remove();
    this.#panels.clear();
    this.#list.replaceChildren();
    const unique = `pg-${crypto.randomUUID()}`;
    const result: Record<string, HTMLElement> = {};
    for (const tab of tabs) {
      const button = doc.createElement("button");
      button.type = "button";
      button.className = "pg-inspector-tab";
      button.textContent = tab.label;
      button.id = `${unique}-${tab.id}-tab`;
      button.dataset.tab = tab.id;
      button.setAttribute("role", "tab");
      const panel = doc.createElement("div");
      panel.className = "pg-inspector-tabpanel";
      panel.id = `${unique}-${tab.id}`;
      panel.dataset.inspectorTab = tab.id;
      panel.setAttribute("role", "tabpanel");
      panel.setAttribute("aria-labelledby", button.id);
      button.setAttribute("aria-controls", panel.id);
      button.onclick = () => this.show(tab.id);
      button.onkeydown = (event) => {
        if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
        event.preventDefault();
        const keys = [...this.#panels.keys()],
          index = keys.indexOf(tab.id);
        const next =
          event.key === "Home"
            ? 0
            : event.key === "End"
              ? keys.length - 1
              : (index + (event.key === "ArrowRight" ? 1 : -1) + keys.length) % keys.length;
        this.show(keys[next]!);
        this.#panels.get(keys[next]!)!.button.focus();
      };
      this.#list.append(button);
      this.element.append(panel);
      this.#panels.set(tab.id, { button, panel });
      result[tab.id] = panel;
    }
    this.#list.hidden = tabs.length < 2;
    this.#active = "";
    const first = tabs.find((t) => t.id === active)?.id ?? tabs[0]?.id;
    if (first) this.show(first, false);
    return result;
  }
  show(id: string, notify = true): void {
    if (!this.#panels.has(id)) return;
    this.#active = id;
    for (const [key, { button, panel }] of this.#panels) {
      const on = key === id;
      button.setAttribute("aria-selected", String(on));
      button.tabIndex = on ? 0 : -1;
      panel.hidden = !on;
    }
    if (notify) this.#onChange?.(id);
  }
}

export interface InspectorIssue {
  /** 同じ問題を描き直しても区別できる鍵。 */
  key: string;
  severity: "error" | "warning";
  message: string;
  elementId?: string;
  actions: { label: string; run(): void }[];
}

/** 文字のはみ出しなどを1行ずつ並べ、その場で直す操作を添える。問題がなければ隠す。 */
export class InspectorIssues {
  readonly element: HTMLElement;
  constructor(doc: Document) {
    this.element = doc.createElement("div");
    this.element.className = "pg-issues";
    this.element.setAttribute("role", "status");
    this.element.setAttribute("aria-label", "問題");
    this.element.hidden = true;
  }
  update(issues: readonly InspectorIssue[]): void {
    const doc = this.element.ownerDocument;
    this.element.replaceChildren(
      ...issues.map((issue) => {
        const row = doc.createElement("div");
        row.className = "pg-issue";
        row.dataset.severity = issue.severity;
        row.dataset.issue = issue.key;
        const text = doc.createElement("span");
        text.className = "pg-issue-message";
        text.textContent = issue.message;
        row.append(text);
        for (const action of issue.actions) {
          const button = doc.createElement("button");
          button.type = "button";
          button.className = "pg-issue-action";
          button.textContent = action.label;
          button.onclick = () => action.run();
          row.append(button);
        }
        return row;
      }),
    );
    this.element.hidden = !issues.length;
  }
}

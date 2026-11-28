// AI に依頼するパネル。会話の記録と、承認を待っている提案（プレビュー・承認・破棄）を表示する。
import { type AssistantEvent, runAssistant, type SendTurn } from "./assistant.ts";
import type { Playground } from "./playground.ts";

export class AssistantPanel {
  readonly #playground: Playground;
  readonly #send: SendTurn;
  readonly #doc: Document;
  /** これまでの会話（API ごとの形。中身は開発サーバーだけが扱う）。 */
  #history: unknown[] = [];
  #busy = false;

  readonly #prompt: HTMLTextAreaElement;
  readonly #sendButton: HTMLButtonElement;
  readonly #log: HTMLElement;
  readonly #proposals: HTMLElement;
  readonly #json: HTMLTextAreaElement;

  constructor(playground: Playground, send: SendTurn) {
    this.#playground = playground;
    this.#send = send;
    this.#doc = playground.aside.ownerDocument;
    const el = <K extends keyof HTMLElementTagNameMap>(tag: K, className = "", text = "") => {
      const node = this.#doc.createElement(tag);
      node.className = className;
      node.textContent = text;
      return node;
    };

    this.#prompt = el("textarea", "pg-prompt");
    this.#prompt.placeholder = "例: タイトルを「2026年の計画」に変えて、図形を左に揃えて（Ctrl+Enter で送信）";
    this.#prompt.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) void this.ask();
    });
    this.#sendButton = el("button", "", "送信");
    this.#sendButton.addEventListener("click", () => void this.ask());
    const reset = el("button", "", "会話をリセット");
    reset.addEventListener("click", () => {
      this.#history = [];
      this.#log.replaceChildren();
    });
    const actions = el("div", "pg-row");
    actions.append(this.#sendButton, reset);
    this.#log = el("div", "pg-log");
    this.#proposals = el("div", "pg-proposals");

    // API キーがなくても、提案の表示と承認を試せるようにする。
    const manual = el("details", "pg-manual");
    this.#json = el("textarea", "pg-json");
    this.#json.placeholder = '{"baseVersion": 0, "label": "…", "edits": [{"type": "setPlainText", "elementId": "…", "text": "…"}]}';
    const proposeButton = el("button", "", "提案する");
    proposeButton.addEventListener("click", () => this.proposeJson());
    manual.append(el("summary", "", "JSON で提案する（API を使わずに試す）"), this.#json, proposeButton);

    playground.aside.append(el("h2", "", "AI に依頼"), this.#prompt, actions, this.#log, el("h2", "", "提案"), this.#proposals, manual);
    playground.canvas.subscribe(() => this.#renderProposals());
    this.#renderProposals();
  }

  async ask(): Promise<void> {
    const prompt = this.#prompt.value.trim();
    if (!prompt || this.#busy) return;
    this.#busy = true;
    this.#sendButton.disabled = true;
    this.#prompt.value = "";
    this.#entry("user", prompt);
    const thinking = this.#entry("note", "考えています…");
    try {
      this.#history = await runAssistant(prompt, this.#history, this.#playground.proposals.tools, this.#send, (e) => this.#onEvent(e));
    } catch (error) {
      this.#entry("error", (error as Error).message);
    } finally {
      thinking.remove();
      this.#busy = false;
      this.#sendButton.disabled = false;
    }
  }

  proposeJson(): void {
    let input: unknown;
    try {
      input = JSON.parse(this.#json.value);
    } catch (error) {
      this.#entry("error", `JSON として読めません: ${(error as Error).message}`);
      return;
    }
    const result = this.#playground.proposals.tools.execute("propose_edits", input);
    this.#onEvent({ kind: "tool", name: "propose_edits", input, result: result.content, isError: result.isError });
  }

  #onEvent(event: AssistantEvent): void {
    if (event.kind === "text") this.#entry("assistant", event.text);
    else if (event.kind === "error") this.#entry("error", event.text);
    else {
      const entry = this.#entry(event.isError ? "tool error" : "tool", `${event.name}${event.isError ? "（エラー）" : ""}`);
      const details = this.#doc.createElement("pre");
      details.textContent = event.result.length > 2000 ? `${event.result.slice(0, 2000)}…` : event.result;
      entry.append(details);
    }
  }

  #entry(kind: string, text: string): HTMLElement {
    const entry = this.#doc.createElement("div");
    entry.className = `pg-entry ${kind}`;
    entry.textContent = text;
    this.#log.append(entry);
    entry.scrollIntoView?.({ block: "end" });
    return entry;
  }

  #renderProposals(): void {
    const pending = this.#playground.proposals.tools.pending();
    if (!pending.length) {
      this.#proposals.textContent = "承認を待っている提案はありません";
      return;
    }
    this.#proposals.replaceChildren(
      ...pending.map((p) => {
        const item = this.#doc.createElement("div");
        item.className = "pg-proposal";
        item.toggleAttribute("data-active", this.#playground.canvas.previewId === p.id);
        const title = this.#doc.createElement("div");
        title.textContent = `${p.label}（要素 ${p.proposal.changes.elements.length} 個）`;
        const row = this.#doc.createElement("div");
        row.className = "pg-row";
        const button = (label: string, onClick: () => void) => {
          const b = this.#doc.createElement("button");
          b.textContent = label;
          b.addEventListener("click", onClick);
          row.append(b);
        };
        if (this.#playground.canvas.previewId === p.id) button("プレビューを閉じる", () => this.#playground.proposals.preview(null));
        else button("プレビュー", () => this.#playground.proposals.preview(p.id));
        button("承認", () => this.#playground.proposals.accept(p.id));
        button("破棄", () => this.#playground.proposals.reject(p.id));
        item.append(title, row);
        return item;
      }),
    );
  }
}

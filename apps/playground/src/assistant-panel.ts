// The panel that asks the AI. It keeps the conversation. What the AI changes goes into the document at once.
import { type AssistantEvent, runAssistant, type SendTurn } from "./assistant.ts";
import type { Playground } from "./playground.ts";

export class AssistantPanel {
  readonly #playground: Playground;
  readonly #send: SendTurn;
  readonly #doc: Document;
  /** The conversation so far, in the shape of each API. Only the development server reads what is in it. */
  #history: unknown[] = [];
  #busy = false;

  readonly #prompt: HTMLTextAreaElement;
  readonly #sendButton: HTMLButtonElement;
  readonly #resetButton: HTMLButtonElement;
  readonly #log: HTMLElement;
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
    this.#sendButton = el("button", "pg-outline", "送信");
    this.#sendButton.addEventListener("click", () => void this.ask());
    // The request that is running ends by setting the history, so a reset waits for the reply.
    this.#resetButton = el("button", "", "会話をリセット");
    this.#resetButton.addEventListener("click", () => {
      if (this.#busy) return;
      this.#history = [];
      this.#log.replaceChildren();
    });
    const actions = el("div", "pg-row");
    actions.append(this.#sendButton, this.#resetButton);
    this.#log = el("div", "pg-log");

    // Edits can be tried without an API key.
    const manual = el("details", "pg-manual");
    this.#json = el("textarea", "pg-json");
    this.#json.placeholder = '{"baseVersion": 0, "title": "…", "edits": [{"type": "setPlainText", "elementId": "…", "text": "…"}]}';
    const editButton = el("button", "pg-outline", "編集する");
    editButton.addEventListener("click", () => void this.editJson());
    manual.append(el("summary", "", "JSON で編集する（API を使わずに試す）"), this.#json, editButton);

    // Above the changes of the AI, which the editor lists in the same tab.
    playground.aside.prepend(el("h2", "", "AI に依頼"), this.#prompt, actions, this.#log, manual);
  }

  async ask(): Promise<void> {
    const prompt = this.#prompt.value.trim();
    if (!prompt || this.#busy) return;
    this.#setBusy(true);
    this.#prompt.value = "";
    this.#entry("user", prompt);
    const thinking = this.#entry("note", "考えています…");
    try {
      const { tools } = this.#playground;
      const agent = { definitions: tools.definitions, execute: this.#playground.callTool };
      this.#history = await runAssistant(prompt, this.#history, agent, this.#send, (e) => this.#onEvent(e));
    } catch (error) {
      this.#entry("error", (error as Error).message);
    } finally {
      thinking.remove();
      this.#setBusy(false);
    }
  }

  async editJson(): Promise<void> {
    let input: unknown;
    try {
      input = JSON.parse(this.#json.value);
    } catch (error) {
      this.#entry("error", `JSON として読めません: ${(error as Error).message}`);
      return;
    }
    const result = await this.#playground.callTool("edit_deck", input);
    this.#onEvent({ kind: "tool", name: "edit_deck", input, result: result.content, isError: result.isError });
  }

  #setBusy(busy: boolean): void {
    this.#busy = busy;
    this.#sendButton.disabled = this.#resetButton.disabled = busy;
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
}

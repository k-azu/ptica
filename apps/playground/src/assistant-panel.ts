// AI に依頼するパネル。会話の記録と、確認を待っている提案を並べ、提案が届いたら確認画面を開く。
import type { ReviewHandlers } from "@ptica/editor-ui";
import { type ClosedProposalStatus, proposalDisplay, reviewInput } from "@ptica/llm-tools";
import { type AssistantEvent, runAssistant, type SendTurn } from "./assistant.ts";
import type { Playground } from "./playground.ts";

export class AssistantPanel {
  readonly #playground: Playground;
  readonly #send: SendTurn;
  readonly #doc: Document;
  /** これまでの会話（API ごとの形。中身は開発サーバーだけが扱う）。 */
  #history: unknown[] = [];
  #busy = false;
  /** Only synchronous tool calls made by this panel produce proposals the person asked for. */
  #executingTool = false;
  /** Proposals that arrived while the person was busy and that they have not looked at yet. */
  readonly #unseen = new Set<string>();
  /** What the list shows, so that a notification that changes none of it does not rebuild the list. */
  #listed: { tools: unknown; key: string } | undefined;
  /** The document version the review was built on, so that only a real change rebuilds it. */
  #version = -1;

  readonly #prompt: HTMLTextAreaElement;
  readonly #sendButton: HTMLButtonElement;
  readonly #resetButton: HTMLButtonElement;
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
    this.#proposals = el("div", "pg-proposals");

    // API キーがなくても、提案の表示と承認を試せるようにする。
    const manual = el("details", "pg-manual");
    this.#json = el("textarea", "pg-json");
    this.#json.placeholder = '{"baseVersion": 0, "label": "…", "edits": [{"type": "setPlainText", "elementId": "…", "text": "…"}]}';
    const proposeButton = el("button", "", "提案する");
    proposeButton.addEventListener("click", () => this.proposeJson());
    manual.append(el("summary", "", "JSON で提案する（API を使わずに試す）"), this.#json, proposeButton);

    playground.aside.append(el("h2", "", "AI に依頼"), this.#prompt, actions, this.#log, el("h2", "", "提案"), this.#proposals, manual);
    playground.canvas.subscribe(() => {
      this.#renderProposals();
      const version = playground.canvas.editor.version;
      if (version === this.#version) return;
      this.#version = version;
      this.#refreshReview();
    });
    // The session shows a proposal that arrives while the person is idle. One that a request of this panel made counts
    // as asked for while the focus is still in the panel, as after sending the request with Ctrl+Enter. Any other one
    // waits in the list instead of taking over the canvas.
    playground.proposals.subscribe((event) => {
      if (event.kind === "proposal") this.#arrived(event.id);
      else {
        this.#unseen.delete(event.id);
        this.#closed(event.id, event.status);
      }
      this.#renderProposals();
    });
    this.#renderProposals();
  }

  async ask(): Promise<void> {
    const prompt = this.#prompt.value.trim();
    if (!prompt || this.#busy) return;
    this.#setBusy(true);
    this.#prompt.value = "";
    this.#entry("user", prompt);
    const thinking = this.#entry("note", "考えています…");
    try {
      this.#history = await runAssistant(prompt, this.#history, this.#panelTools(), this.#send, (e) => this.#onEvent(e));
    } catch (error) {
      this.#entry("error", (error as Error).message);
    } finally {
      thinking.remove();
      this.#setBusy(false);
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
    const result = this.#panelTools().execute("propose_edits", input);
    this.#onEvent({ kind: "tool", name: "propose_edits", input, result: result.content, isError: result.isError });
  }

  #setBusy(busy: boolean): void {
    this.#busy = busy;
    this.#sendButton.disabled = this.#resetButton.disabled = busy;
  }

  #panelTools() {
    const tools = this.#playground.proposals.tools;
    return {
      // The tools build the definitions on first use, which executing a tool does not need.
      get definitions() {
        return tools.definitions;
      },
      execute: (name: string, input: unknown) => {
        const previous = this.#executingTool;
        this.#executingTool = true;
        try {
          return tools.execute(name, input);
        } finally {
          this.#executingTool = previous;
        }
      },
    };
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

  /** 反映・差し戻しを確認画面から受け取る。古い版を反映しないのは store の役目で、ここはその理由を伝える。 */
  readonly #review: ReviewHandlers = {
    accept: (request) => {
      const { proposals } = this.#playground;
      try {
        const result = proposals.accept(request.id, {
          ...(request.variant === undefined ? {} : { variant: request.variant }),
          ...(request.units ? { units: request.units } : {}),
          ...(request.comment ? { comment: request.comment } : {}),
        });
        return result.ok ? { ok: true } : { ok: false, message: result.errors.map((error) => error.message).join(" / ") };
      } catch (error) {
        // 押した時点で改訂が届いていた提案は、もう反映できない（D10）。確認画面は改訂版に差し替わっている。
        const status = proposals.tools.proposalStatus(request.id);
        return { ok: false, revised: status.status === "replaced", message: (error as Error).message };
      }
    },
    reject: (request) => {
      for (const id of request.ids)
        this.#playground.proposals.reject(id, request.comment === undefined ? {} : { comment: request.comment });
      return { ok: true };
    },
    later: () => this.#playground.closeReview(),
  };

  /** 確認画面を開く。使えない提案は開かない。 */
  #openReview(id: string): boolean {
    const input = reviewInput(this.#playground.proposals.tools, id);
    if (!input || input.blocked) return false;
    this.#playground.openReview(input, this.#review);
    this.#unseen.delete(id);
    this.#renderProposals();
    return true;
  }

  /** 開いている確認画面を、今の文書の上で出し直す（改訂・作り直し・待っている提案の数）。 */
  #refreshReview(): void {
    const id = this.#playground.reviewId;
    if (id === undefined) return;
    const input = reviewInput(this.#playground.proposals.tools, id);
    // 反映や差し戻しで終わった提案は、続く closed の通知で閉じる。
    if (input && input.blocked?.reason !== "closed") this.#playground.updateReview(input);
  }

  /** 提案が届いたとき。確認中なら改訂だけを差し替え、ほかは一覧で待たせる（L9、L10、R12）。 */
  #arrived(id: string): void {
    const { proposals, canvas } = this.#playground;
    const reviewing = this.#playground.reviewId;
    const input = reviewInput(proposals.tools, id);
    if (reviewing !== undefined) {
      if (input?.revisions.some((revision) => revision.id === reviewing)) this.#playground.updateReview(input);
      else {
        this.#unseen.add(id);
        this.#refreshReview();
      }
      return;
    }
    const asked = this.#executingTool && this.#playground.aside.contains(this.#doc.activeElement);
    const trigger = proposalDisplay({ asked }) === "explicit" ? "explicit" : "automatic";
    if (!(canvas.canShowProposal({ trigger }) && this.#openReview(id))) this.#unseen.add(id);
  }

  /** 提案が終わったとき。確認していた提案なら閉じ、決めたのなら次の提案を開く（L10）。 */
  #closed(id: string, status: ClosedProposalStatus): void {
    if (this.#playground.reviewId !== id) return;
    // 改訂は同じ確認画面に差し替わるので、閉じない。
    if (status.status === "replaced") return;
    this.#playground.closeReview();
    if (status.status === "withdrawn") return;
    const next = this.#playground.proposals.tools.pending()[0];
    if (next) this.#openReview(next.id);
  }

  #renderProposals(): void {
    const { proposals, canvas } = this.#playground;
    const pending = proposals.tools.pending();
    const reviewing = this.#playground.reviewId;
    if (reviewing !== undefined) this.#unseen.delete(reviewing);
    // The canvas notifies on every caret move and keystroke. Rebuild the list only when what it shows can change.
    const key = JSON.stringify([reviewing, canvas.editor.version, pending.map((p) => p.id), [...this.#unseen]]);
    if (this.#listed?.tools === proposals.tools && this.#listed.key === key) return;
    this.#listed = { tools: proposals.tools, key };
    if (!pending.length) {
      this.#proposals.textContent = "承認を待っている提案はありません";
      return;
    }
    const items = pending.map((p) => {
      const item = this.#doc.createElement("div");
      item.className = "pg-proposal";
      item.toggleAttribute("data-active", reviewing === p.id);
      item.toggleAttribute("data-new", this.#unseen.has(p.id));
      const title = this.#doc.createElement("div");
      title.textContent = `${this.#unseen.has(p.id) ? "【新着】" : ""}${p.label}（要素 ${p.proposal.changes.elements.length} 個）`;
      item.append(title);
      // A proposal that no longer applies to the current document shows why instead of a preview.
      const status = proposals.tools.proposalStatus(p.id);
      if (status.status === "needs-rebuild") {
        const reason = this.#doc.createElement("div");
        reason.className = "pg-proposal-conflict";
        reason.textContent = `今の文書には反映できません: ${status.conflicts.map((c) => c.message).join(" / ")}`;
        item.append(reason);
      }
      const row = this.#doc.createElement("div");
      row.className = "pg-row";
      const button = (label: string, onClick: () => void, disabled = false) => {
        const b = this.#doc.createElement("button");
        b.textContent = label;
        b.disabled = disabled;
        b.addEventListener("click", onClick);
        row.append(b);
      };
      const stale = status.status === "needs-rebuild";
      if (reviewing === p.id) button("確認を閉じる", () => this.#playground.closeReview());
      else button("確認", () => this.#openReview(p.id), stale);
      button("反映", () => proposals.accept(p.id), stale);
      button("差し戻す", () => proposals.reject(p.id));
      item.append(row);
      return item;
    });
    const nodes: HTMLElement[] = [];
    if (this.#unseen.size) {
      const notice = this.#doc.createElement("div");
      notice.className = "pg-proposal-notice";
      notice.setAttribute("role", "status");
      notice.textContent = `新しい提案が ${this.#unseen.size} 件あります。「確認」で開けます`;
      nodes.push(notice);
    }
    this.#proposals.replaceChildren(...nodes, ...items);
  }
}

// AI に依頼するパネル。会話の記録を残し、届いた提案はエディタの提案の一覧とトーストに任せる。
import type { ProposalListHandlers, ReviewHandlers } from "@ptica/editor-ui";
import {
  type ClosedProposalStatus,
  nextProposal,
  type ProposalListInput,
  proposalArrival,
  proposalListInput,
  reviewInput,
} from "@ptica/llm-tools";
import { type AssistantEvent, runAssistant, type SendTurn } from "./assistant.ts";
import type { Playground } from "./playground.ts";

export class AssistantPanel {
  readonly #playground: Playground;
  readonly #send: SendTurn;
  readonly #doc: Document;
  /** これまでの会話（API ごとの形。中身は開発サーバーだけが扱う）。 */
  #history: unknown[] = [];
  #busy = false;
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

    // API キーがなくても、提案の表示と反映を試せるようにする。
    const manual = el("details", "pg-manual");
    this.#json = el("textarea", "pg-json");
    this.#json.placeholder = '{"baseVersion": 0, "label": "…", "edits": [{"type": "setPlainText", "elementId": "…", "text": "…"}]}';
    const proposeButton = el("button", "", "提案する");
    proposeButton.addEventListener("click", () => this.proposeJson());
    manual.append(el("summary", "", "JSON で提案する（API を使わずに試す）"), this.#json, proposeButton);

    playground.aside.append(el("h2", "", "AI に依頼"), this.#prompt, actions, this.#log, manual);
    playground.canvas.subscribe(() => {
      this.#renderProposals();
      const version = playground.canvas.editor.version;
      if (version === this.#version) return;
      this.#version = version;
      this.#refreshReview();
    });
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
      this.#history = await runAssistant(prompt, this.#history, this.#playground.proposals.tools, this.#send, (e) => this.#onEvent(e));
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
    const result = this.#playground.proposals.tools.execute("propose_edits", input);
    this.#onEvent({ kind: "tool", name: "propose_edits", input, result: result.content, isError: result.isError });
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
    later: () => this.#later(),
  };

  /** 一覧の操作。カードからの差し戻しはコメントなしで、すぐ送り返す（U5）。 */
  readonly #list: ProposalListHandlers = {
    review: (id) => {
      this.#openReview(id);
    },
    accept: (id) => {
      try {
        const result = this.#playground.proposals.accept(id);
        if (!result.ok) this.#failed(result.errors.map((error) => error.message).join(" / "));
      } catch (error) {
        this.#failed((error as Error).message);
      }
    },
    reject: (ids) => {
      try {
        for (const id of ids) this.#playground.proposals.reject(id);
      } catch (error) {
        this.#failed((error as Error).message);
      }
    },
  };

  /** 反映や差し戻しができなかったとき（T6）。 */
  #failed(message: string): void {
    this.#playground.notify({ kind: "error", text: `反映できませんでした。${message}` });
  }

  /** 確認画面を開く。使えない提案は開かない。 */
  #openReview(id: string): boolean {
    const input = reviewInput(this.#playground.proposals.tools, id);
    if (!input || input.blocked) return false;
    this.#playground.openReview(input, this.#review);
    this.#unseen.delete(id);
    this.#renderProposals();
    return true;
  }

  /** あとで確認。残っている提案の数を知らせ、「確認する」で一番上の提案を開く（T4）。 */
  #later(): void {
    this.#playground.closeReview();
    const list = proposalListInput(this.#playground.proposals.tools);
    this.#playground.notifyWaiting(list.items.length, () => {
      const next = nextProposal(list);
      if (next) this.#openReview(next);
    });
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
    const action = proposalArrival({
      reviewing,
      revises: reviewing !== undefined && (id === reviewing || (input?.revisions.some((r) => r.id === reviewing) ?? false)),
      canShow: canvas.canShowProposal({ trigger: "explicit" }),
    });
    if (action === "swap") {
      if (input) this.#playground.updateReview(input);
      return;
    }
    if (action === "open" && this.#openReview(id)) return;
    this.#unseen.add(id);
    // 確認中の画面は、待っている提案が増えたことを知らせる（B4）。
    this.#refreshReview();
  }

  /** 提案が終わったとき。確認していた提案なら閉じ、決めたのなら次の提案を開く（L10）。 */
  #closed(id: string, status: ClosedProposalStatus): void {
    // 改訂は同じ確認画面に差し替わるので、何も知らせない。
    if (status.status === "replaced") return;
    const reviewing = this.#playground.reviewId === id;
    const list = proposalListInput(this.#playground.proposals.tools);
    const decision = list.history.find((entry) => entry.id === id);
    // 確認画面を開いたまま取り下げられた提案は、画面が理由を出して止まる（B3）。
    if (status.status === "withdrawn" && reviewing) return;
    if (decision) this.#playground.notifyDecision([decision], { rebuild: list.rebuild, undo: () => this.#undo() });
    if (!reviewing) return;
    this.#playground.closeReview();
    const next = nextProposal(list, [id]);
    if (next) this.#openReview(next);
  }

  /** トーストの「元に戻す」。Ctrl+Z と同じ一歩を戻す。 */
  #undo(): void {
    this.#playground.canvas.undo();
  }

  #renderProposals(): void {
    const { proposals, canvas } = this.#playground;
    const reviewing = this.#playground.reviewId;
    if (reviewing !== undefined) this.#unseen.delete(reviewing);
    for (const id of [...this.#unseen]) if (!proposals.tools.pending().some((p) => p.id === id)) this.#unseen.delete(id);
    // The canvas notifies on every caret move and keystroke. Rebuild the list only when what it shows can change.
    const key = JSON.stringify([reviewing, canvas.editor.version, proposals.tools.pending().map((p) => p.id), [...this.#unseen]]);
    if (this.#listed?.tools === proposals.tools && this.#listed.key === key) return;
    this.#listed = { tools: proposals.tools, key };
    const list: ProposalListInput = proposalListInput(proposals.tools);
    this.#playground.showProposals(list, this.#list, {
      unseen: [...this.#unseen],
      emptyHint: "AI に依頼すると、ここに届き、すぐに確認画面が開きます。",
    });
  }
}

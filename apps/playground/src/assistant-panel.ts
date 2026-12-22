// The panel that asks the AI. It keeps the conversation and leaves the proposals that arrive to the editor's list,
// review and notices.
import { failureNotice, type ProposalListHandlers, type ReviewHandlers } from "@ptica/editor-ui";
import { nextProposal, type ProposalListInput, proposalArrival, proposalListInput, type ReviewInput, reviewInput } from "@ptica/llm-tools";
import { type AssistantEvent, runAssistant, type SendTurn } from "./assistant.ts";
import type { Playground } from "./playground.ts";

export class AssistantPanel {
  readonly #playground: Playground;
  readonly #send: SendTurn;
  readonly #doc: Document;
  /** The conversation so far, in the shape of each API. Only the development server reads what is in it. */
  #history: unknown[] = [];
  #busy = false;
  /** Proposals that arrived while the person was busy and that they have not looked at yet. */
  readonly #unseen = new Set<string>();
  /** What the list shows, so that a notification that changes none of it does not rebuild the list. */
  #listed: { tools: unknown; key: string } | undefined;
  /** The document version the review was built on, so that only a real change rebuilds it. */
  #version = -1;
  /** The proposals the open review decides on, such as every proposal of a comparison. */
  #reviewed: readonly string[] = [];
  /** The proposals that the decision in progress has closed so far, which are told together once it ends. */
  #closing: string[] | undefined;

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

    // Proposals can be shown and applied without an API key.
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
      // A decision moves the review on itself once it has closed everything it closes.
      if (!this.#closing) this.#refreshReview();
    });
    playground.proposals.subscribe((event) => {
      if (event.kind === "proposal") this.#arrived(event.id);
      // A revision takes the place of the proposal it revises in the same review, so it tells nothing.
      else if (event.status.status !== "replaced") {
        this.#unseen.delete(event.id);
        if (this.#closing) this.#closing.push(event.id);
        else this.#ended([event.id]);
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

  /** The decisions of the review. The store refuses a version the person did not see; this says why in their words. */
  readonly #review: ReviewHandlers = {
    accept: (request) => {
      const { proposals, canvas } = this.#playground;
      // A revision that arrived before the press replaced the proposal, and the review shows it instead (D10, B2).
      if (proposals.tools.proposalStatus(request.id).status === "replaced") return { ok: false, revised: true };
      // The review is drawn again on every change of the document, so another version is one the person did not see.
      if (request.version !== canvas.editor.version) return { ok: false, changed: true };
      const selection = {
        ...(request.variant === undefined ? {} : { variant: request.variant }),
        ...(request.units ? { units: request.units } : {}),
        ...(request.comment ? { comment: request.comment } : {}),
      };
      return { ok: this.#decide(() => proposals.accept(request.id, selection)) };
    },
    reject: (request) => ({ ok: this.#reject(request.ids, request.comment === undefined ? {} : { comment: request.comment }) }),
    later: () => this.#later(),
  };

  /** The list's own buttons. A card sends a proposal back at once and without a comment (U5). */
  readonly #list: ProposalListHandlers = {
    review: (id) => {
      this.#openReview(id);
    },
    accept: (id) => {
      if (!this.#decide(() => this.#playground.proposals.accept(id))) this.#playground.notify(failureNotice("accept"));
    },
    reject: (ids) => {
      if (!this.#reject(ids)) this.#playground.notify(failureNotice("reject"));
    },
  };

  /**
   * Runs a decision of the person and returns whether it went through. Everything it closes is told as one and moves
   * the review on once it ends (T1–T3, L10). What went wrong is written for developers, so it stays in the console.
   */
  #decide(run: () => { ok: boolean }): boolean {
    const closed: string[] = [];
    this.#closing = closed;
    try {
      const result = run();
      if (!result.ok) console.warn("The proposal was not applied:", result);
      return result.ok;
    } catch (error) {
      console.warn("The decision failed:", error);
      return false;
    } finally {
      this.#closing = undefined;
      if (closed.length) this.#ended(closed);
    }
  }

  /** Sends proposals back as one decision, such as a chain from its card or every proposal of a comparison. */
  #reject(ids: readonly string[], options: { comment?: string } = {}): boolean {
    return this.#decide(() => {
      for (const id of ids) this.#playground.proposals.reject(id, options);
      return { ok: true };
    });
  }

  /** Opens the review of a proposal. A proposal that cannot be applied does not open. */
  #openReview(id: string): boolean {
    const input = reviewInput(this.#playground.proposals.tools, id);
    if (!input || input.blocked) return false;
    this.#show(input);
    this.#playground.openReview(input, this.#review);
    this.#unseen.delete(id);
    this.#renderProposals();
    return true;
  }

  /** Shows another state of the review that is open: a revision, a smaller group, the count of what waits, or why it stopped. */
  #updateReview(input: ReviewInput): void {
    this.#show(input);
    this.#playground.updateReview(input);
  }

  /** Remembers the proposals the open review decides on. A review that stopped keeps the ones it showed. */
  #show(input: ReviewInput): void {
    if (!input.blocked) this.#reviewed = input.proposals.map((proposal) => proposal.id);
  }

  /** あとで確認. Says how many proposals wait; 確認する opens the first one that waits when it is pressed (T4). */
  #later(): void {
    this.#playground.closeReview();
    const { tools } = this.#playground.proposals;
    this.#playground.notifyWaiting(proposalListInput(tools).items.length, () => {
      const next = nextProposal(proposalListInput(tools));
      if (next) this.#openReview(next);
    });
  }

  /**
   * Draws the review that is open again on the current document: a revision, a rebuild, or how many proposals wait. A
   * comparison or a chain whose own proposal stopped applying keeps reviewing what of it still applies (R9).
   */
  #refreshReview(): void {
    const id = this.#playground.reviewId;
    if (id === undefined) return;
    const { tools } = this.#playground.proposals;
    const input = reviewInput(tools, id);
    // A proposal that was decided ends the review where the decision is told.
    if (!input || input.blocked?.reason === "closed") return;
    this.#updateReview((input.blocked && this.#rest([id])) || input);
  }

  /** What is left of the open review once `gone` no longer applies, or undefined when none of it is. */
  #rest(gone: readonly string[]): ReviewInput | undefined {
    const { tools } = this.#playground.proposals;
    const next = nextProposal(proposalListInput(tools), gone, this.#reviewed);
    const input = next === undefined ? undefined : reviewInput(tools, next);
    return input?.proposals.some((proposal) => this.#reviewed.includes(proposal.id)) ? input : undefined;
  }

  /**
   * A proposal arrived. A revision of any proposal the review shows takes its place there, such as the other side of
   * a comparison; any other proposal waits in the list (L9, L10, R12).
   */
  #arrived(id: string): void {
    const { proposals, canvas } = this.#playground;
    const reviewing = this.#playground.reviewId;
    const replaced = reviewInput(proposals.tools, id)?.revisions.map((revision) => revision.id) ?? [];
    // The review stays on its own proposal, or on the revision of it.
    const primary = reviewing !== undefined && replaced.includes(reviewing) ? id : reviewing;
    const next = primary === undefined ? undefined : reviewInput(proposals.tools, primary);
    const action = proposalArrival({
      reviewing,
      revises: !next?.blocked && (next?.proposals.some((proposal) => proposal.id === id) ?? false),
      canShow: canvas.canShowProposal({ trigger: "explicit" }),
    });
    if (action === "swap") {
      this.#updateReview(next!);
      return;
    }
    if (action === "open" && this.#openReview(id)) return;
    this.#unseen.add(id);
    // The review that is open says that one more proposal waits (B4).
    this.#refreshReview();
  }

  /**
   * Proposals closed together, by a decision of the person or because the agent withdrew one. The editor tells it in
   * one notice. What is left of the review's own proposals stays on screen, such as the rest of a comparison after
   * one of it went back or was withdrawn (K2-8, R9). A decision that leaves none of them ends the review and opens the
   * next one that waits (L10); a withdrawal that leaves none keeps it open to say why it stopped (B3). Anything else
   * only redraws the review, which counts what waits (B4).
   */
  #ended(closed: readonly string[]): void {
    const { tools } = this.#playground.proposals;
    const reviewing = this.#playground.reviewId;
    const reviewed = reviewing === undefined ? [] : this.#reviewed;
    const list = proposalListInput(tools);
    // In the order the person saw them, such as the steps of a chain, oldest first.
    const seen = (id: string) => (reviewed.includes(id) ? reviewed.indexOf(id) : reviewed.length);
    const decisions = closed.flatMap((id) => list.history.filter((decision) => decision.id === id)).sort((a, b) => seen(a.id) - seen(b.id));
    this.#playground.notifyDecision(decisions, { rebuild: list.rebuild, undo: () => this.#undo() });
    if (reviewing === undefined) return;
    if (!closed.some((id) => reviewed.includes(id))) {
      this.#refreshReview();
      return;
    }
    const rest = this.#rest(closed);
    if (rest) {
      this.#updateReview(rest);
      return;
    }
    const status = tools.proposalStatus(reviewing).status;
    if (status === "withdrawn" || status === "base-withdrawn") {
      this.#refreshReview();
      return;
    }
    const next = nextProposal(list, closed, reviewed);
    this.#playground.closeReview();
    if (next) this.#openReview(next);
  }

  /** The notice's 元に戻す, which takes back the same step as Ctrl+Z. */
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

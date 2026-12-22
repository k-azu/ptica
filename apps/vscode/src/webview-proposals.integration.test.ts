// @vitest-environment happy-dom
// The view decides on proposals as the playground does, with the messages in the order the extension host sends them:
// for an accept, the accepting mark, the list, the document and the end of the mark come before the reply. The host
// here applies the decisions with the extension's own rules (proposal-decisions.ts) on a real document session.
//
// The tests share one view, as the webview module starts once, and each leaves no proposal waiting.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  type Operation,
} from "@ptica/extension-office/model";
import { DocumentSession } from "@ptica/host-tools";
import { proposalListInput, reviewInput } from "@ptica/llm-tools";
import { beforeAll, expect, it, vi } from "vitest";
import { documentSdk } from "./extensions.ts";
import {
  acceptProposal,
  type DecisionDocument,
  type DecisionEffects,
  decide,
  ProposalDecisions,
  rejectProposals,
} from "./proposal-decisions.ts";
import type { HostArgs, Request, Snapshot } from "./protocol.ts";

function deck() {
  const deck = createEmptyDeck();
  const box = (id: string, text: string) =>
    createTextBox(id, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));
  deck.slides.push(createSlide("s1", [box("title", "古い")]), createSlide("s2", [box("body", "本文")]));
  return deck;
}

/** The extension host of one document, with the extension's message order and decisions. */
class Host {
  /** Whether the next write fails, as when the file cannot be written. */
  failWrite = false;
  /** The messages to the view held back, to deliver them later in their order. */
  held: unknown[] | undefined;
  extensions: unknown;
  readonly model: DecisionDocument;
  readonly effects: DecisionEffects;
  /** The documents the host wrote, as VS Code's undo stack holds them, and the place of the one it shows. */
  readonly written: Deck[] = [];
  at = 0;

  constructor() {
    this.model = {
      images: Object.create(null),
      stagedImages: Object.create(null),
      measure: async () => [],
      decisions: new ProposalDecisions((id) => this.post({ kind: "accepting", id })),
      session: new DocumentSession(
        documentSdk(),
        deck(),
        async (next) => {
          if (this.failWrite) return false;
          this.written.splice(++this.at, Infinity, next);
          return true;
        },
        { onProposalClosed: () => this.postProposals() },
      ),
    };
    this.written.push(this.model.session.editor.deck);
    this.effects = { reload: () => {}, release: () => {}, broadcast: () => this.post({ kind: "state", state: this.snapshot() }) };
  }

  get tools() {
    return this.model.session.tools;
  }

  snapshot(): Snapshot {
    const { editor } = this.model.session;
    return {
      deck: editor.deck,
      version: editor.version,
      images: {},
      accepting: this.model.decisions.accepting,
      extensions: this.extensions as Snapshot["extensions"],
      title: "deck",
      dirty: false,
      proposals: proposalListInput(this.tools),
    };
  }

  /** Posts in order: each message reaches the view in a task of its own, as a webview's messages do. */
  post(message: unknown): void {
    if (this.held) this.held.push(message);
    else setTimeout(() => window.dispatchEvent(new MessageEvent("message", { data: message })));
  }

  release(): void {
    const held = this.held ?? [];
    this.held = undefined;
    for (const message of held) this.post(message);
  }

  postProposals(): void {
    this.post({ kind: "proposals", proposals: proposalListInput(this.tools) });
  }

  /** Takes in a version of the document from outside the view, as VS Code's undo or a change of the file gives it. */
  showVersion(next: Deck): void {
    const { session } = this.model;
    const baseVersion = session.editor.version;
    const operations = session.ingest(next);
    if (!operations.length) return;
    this.post({ kind: "patch", patch: { baseVersion, version: session.editor.version, operations, images: {} } });
    if (this.tools.pending().length) this.postProposals();
  }

  /** A change of the document that does not come from the view, such as an edit of the file in another editor. */
  async edit(operations: readonly Record<string, unknown>[]): Promise<void> {
    const { session } = this.model;
    const baseVersion = session.editor.version;
    await session.apply(operations as Operation[], baseVersion);
    this.post({ kind: "patch", patch: { baseVersion, version: session.editor.version, operations, images: {} } });
    if (this.tools.pending().length) this.postProposals();
  }

  postReview(id: string, replaces?: string): void {
    const review = reviewInput(this.tools, id);
    if (!review) throw new Error(`Unknown proposal ${id}`);
    const version = this.model.session.editor.version;
    this.post({ kind: "proposal", id, ...(replaces ? { replaces } : {}), label: review.title, version, review, images: {} });
  }

  /** The agent proposes, and the host shows it as the extension does: its review, then the list. */
  propose(input: Record<string, unknown>): string {
    const result = this.tools.execute("propose_edits", { baseVersion: this.model.session.editor.version, ...input });
    if (result.isError) throw new Error(result.content);
    const id = JSON.parse(result.content).proposalId as string;
    const replaced = typeof input.proposalId === "string" ? input.proposalId : undefined;
    this.postReview(id, replaced);
    this.postProposals();
    return id;
  }

  async receive(message: Request): Promise<void> {
    if (message.kind !== "request") return;
    try {
      const value = await this.handle(message.method, message.args, message.extensions);
      this.post({ kind: "reply", id: message.id, value });
    } catch (error) {
      this.post({ kind: "reply", id: message.id, error: (error as Error).message });
    }
  }

  async handle(method: string, args: unknown, extensions: unknown): Promise<unknown> {
    const { model, effects } = this;
    if (method === "state") {
      this.extensions = extensions;
      return this.snapshot();
    }
    if (method === "ready") return true;
    if (method === "showProposal") {
      const { id } = args as { id: string };
      const latest = this.tools.latestProposal(id);
      this.postReview(latest, latest === id ? undefined : id);
      return true;
    }
    if (method === "accept") {
      const request = args as HostArgs<"accept">;
      return decide(model, request.id, "accept", () => acceptProposal(model, request, effects));
    }
    if (method === "reject") {
      const { ids, comment } = args as HostArgs<"reject">;
      return rejectProposals(model, ids, comment, effects);
    }
    if (method === "undo" || method === "redo") {
      const to = this.at + (method === "undo" ? -1 : 1);
      if (to < 0 || to >= this.written.length) return true;
      this.at = to;
      this.showVersion(this.written[to]!);
      return true;
    }
    throw new Error(`The test host does not handle ${method}.`);
  }
}

const host = new Host();
Object.assign(globalThis, {
  acquireVsCodeApi: () => ({ postMessage: (message: Request) => setTimeout(() => void host.receive(message)) }),
});

/** Lets every message on its way arrive and every reply come back. */
async function settle(): Promise<void> {
  for (let i = 0; i < 40; i++) await new Promise((resolve) => setTimeout(resolve, 1));
}
const root = () => document.getElementById("app")!;
const reviewId = () => root().dataset.review;
const notice = () => document.querySelector(".pg-notice")?.textContent ?? "";
const banners = () => [...document.querySelectorAll(".pg-review-banner")].map((banner) => banner.textContent).join("");
const button = (within: ParentNode, label: string) =>
  [...within.querySelectorAll<HTMLButtonElement>("button")].find((candidate) => candidate.textContent === label)!;
const panel = () => document.querySelector<HTMLElement>(".pg-review-panel")!;
const accept = () => document.querySelector<HTMLButtonElement>(".pg-review-accept")!;
const choose = (index: number) => {
  const radio = document.querySelectorAll<HTMLInputElement>('.pg-review-choice input[type="radio"]')[index]!;
  radio.checked = true;
  radio.dispatchEvent(new Event("change", { bubbles: true }));
};
const title = (text: string) => ({ type: "setPlainText", elementId: "title", text });
const notes = (slideId: string, text: string) => ({ type: "setSlideProps", slideId, props: { notes: text } });
const text = (elementId: string) => {
  for (const slide of host.model.session.editor.deck.slides)
    for (const element of slide.elements)
      if (element.id === elementId && element.type === "shape")
        return element.text?.paragraphs
          .map((p) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "")).join(""))
          .join("\n");
  return undefined;
};

// Loading the view with the standard editor and drawing it in happy-dom takes a few seconds, and several times that
// under the concurrent load of a full check.
beforeAll(async () => {
  // happy-dom has no font loading, which the view watches to draw again.
  Object.defineProperty(document, "fonts", { value: Object.assign(new EventTarget(), { ready: Promise.resolve() }), configurable: true });
  document.body.innerHTML = '<div id="app"></div><div id="error"></div>';
  await import("./webview.ts");
  await vi.waitFor(() => expect(document.querySelector(".pg-canvas")).not.toBeNull(), { timeout: 20_000 });
  await settle();
}, 30_000);

it("ends a comparison when the person applies its second proposal, and opens the proposal that waited", async () => {
  const first = host.propose({ label: "短くする", request: "短く", edits: [title("A")] });
  const second = host.propose({ label: "強調する", request: "強調", edits: [title("B")] });
  const waiting = host.propose({ label: "ノート", edits: [notes("s2", "メモ")] });
  await settle();
  expect(reviewId()).toBe(first);
  expect(document.querySelectorAll('.pg-review-choice input[type="radio"]')).toHaveLength(2);
  choose(1);
  accept().click();
  await settle();
  expect(host.tools.proposalStatus(second).status).toBe("accepted");
  expect(text("title")).toBe("B");
  // The review moves on to the proposal that waited, never to an empty review of the one left behind.
  expect(reviewId()).toBe(waiting);
  expect(document.querySelectorAll(".pg-review-card").length).toBeGreaterThan(0);
  expect(notice()).toContain("「強調する」を反映しました。「短くする」は作り直しが必要になりました。");
  button(panel(), "差し戻す").click();
  await settle();
  expect(reviewId()).toBeUndefined();
  expect(notice()).toContain("「ノート」を差し戻しました。");
}, 30_000);

it("keeps comparing what is left when the person sends one proposal back from its column", async () => {
  const first = host.propose({ label: "太字にする", request: "太く", edits: [title("C")] });
  const second = host.propose({ label: "言い換える", request: "言い換え", edits: [title("D")] });
  const waiting = host.propose({ label: "別のノート", edits: [notes("s2", "別")] });
  await settle();
  expect(reviewId()).toBe(first);
  document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value = "言い換えのほうがいい";
  document.querySelector<HTMLButtonElement>('.pg-review-drop[aria-label="「太字にする」だけを差し戻す"]')!.click();
  await settle();
  expect(host.tools.proposalStatus(first).status).toBe("rejected");
  // What is left is reviewed in place, with what the person wrote, and nothing says it was revised.
  expect(reviewId()).toBe(second);
  expect(document.querySelectorAll(".pg-review-drop")).toHaveLength(0);
  expect(document.querySelector<HTMLTextAreaElement>(".pg-review-comment")!.value).toBe("言い換えのほうがいい");
  expect(banners()).not.toContain("改訂");
  expect(notice()).toContain("「太字にする」を差し戻しました。");
  accept().click();
  await settle();
  expect(text("title")).toBe("D");
  expect(reviewId()).toBe(waiting);
  button(panel(), "差し戻す").click();
  await settle();
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("says once what a chain applied and which other proposals it left needing a rebuild", async () => {
  const base = host.propose({ label: "土台", edits: [notes("s1", "一")] });
  host.propose({ label: "続き", after: base, edits: [title("続き")] });
  host.propose({ label: "別の依頼", edits: [title("別")] });
  await settle();
  button(panel(), "あとで確認").click();
  await settle();
  button(document.querySelector(".pg-proposal-group:not(.pg-proposal-group-warn)")!, "確認").click();
  await settle();
  expect(accept().textContent).toContain("2件");
  accept().click();
  await settle();
  expect(text("title")).toBe("続き");
  expect(notice()).toContain("「土台」、「続き」を反映しました。「別の依頼」は作り直しが必要になりました。");
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("refuses the accept of a version a revision replaced, says so in the review and applies nothing", async () => {
  const before = host.model.session.editor.version;
  const id = host.propose({ label: "ノートを書く", edits: [notes("s2", "最初")] });
  await settle();
  expect(reviewId()).toBe(id);
  // The revision is on its way to the view when the person presses 反映.
  host.held = [];
  const revision = host.propose({ label: "ノートを書く", proposalId: id, edits: [notes("s2", "改訂")] });
  accept().click();
  await vi.waitFor(() => expect(host.held!.some((m) => (m as { kind: string }).kind === "reply")).toBe(true));
  host.release();
  await settle();
  expect(host.tools.proposalStatus(revision).status).toBe("pending");
  expect(host.model.session.editor.version).toBe(before);
  expect(reviewId()).toBe(revision);
  expect(banners()).toContain("反映しませんでした。押したときに AI の改訂が届いていたためです。");
  button(panel(), "差し戻す").click();
  await settle();
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("refuses an accept in the editor's words: a document that changed, or one the host could not write", async () => {
  const id = host.propose({ label: "本文のノート", edits: [notes("s2", "本文")] });
  await settle();
  expect(reviewId()).toBe(id);
  // The host's document changes, and the view has not heard of it yet.
  await host.model.session.apply([notes("s1", "人の編集")] as never, host.model.session.editor.version);
  accept().click();
  await settle();
  expect(host.tools.proposalStatus(id).status).toBe("pending");
  expect(banners()).toContain("反映しませんでした。押したときに文書が変わっていたためです。");
  // The view catches up, and then the host cannot write the document: the review says so in its words, never in the
  // host's English.
  host.effects.broadcast();
  await settle();
  host.failWrite = true;
  accept().click();
  await settle();
  host.failWrite = false;
  expect(banners()).toContain("反映できませんでした。もう一度お試しください。");
  expect(banners()).not.toMatch(/[A-Za-z]{4}/);
  button(panel(), "差し戻す").click();
  await settle();
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("tells in the editor's words when a card cannot apply a proposal", async () => {
  host.propose({ label: "本文を変える", edits: [{ type: "setPlainText", elementId: "body", text: "新しい本文" }] });
  await settle();
  button(panel(), "あとで確認").click();
  await settle();
  host.failWrite = true;
  const card = [...document.querySelectorAll(".pg-proposal-card")].find((node) => node.textContent?.includes("本文を変える"))!;
  button(card, "反映").click();
  await settle();
  host.failWrite = false;
  expect(document.querySelector(".pg-notice")?.textContent).toContain("反映できませんでした。もう一度お試しください。");
  expect(text("body")).toBe("本文");
  button(card, "差し戻す").click();
  await settle();
  expect(notice()).toContain("「本文を変える」を差し戻しました。");
}, 30_000);

it("keeps the comment's own undo while it stops the document's undo during a review", async () => {
  host.propose({ label: "キーのノート", edits: [notes("s2", "キー")] });
  await settle();
  const reached: KeyboardEvent[] = [];
  const listen = (event: Event) => reached.push(event as KeyboardEvent);
  // VS Code takes the keys that reach the window.
  window.addEventListener("keydown", listen);
  const press = (target: Element) => {
    const event = new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true });
    target.dispatchEvent(event);
    return event;
  };
  try {
    const comment = press(document.querySelector(".pg-review-comment")!);
    expect(comment.defaultPrevented).toBe(false);
    const pane = press(document.querySelector(".pg-review-pane")!);
    expect(pane.defaultPrevented).toBe(true);
    expect(reached).toHaveLength(0);
  } finally {
    window.removeEventListener("keydown", listen);
  }
  button(panel(), "差し戻す").click();
  await settle();
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("sends a chain back from its card as one decision and says so once, never as a failure", async () => {
  const base = host.propose({ label: "土台", edits: [notes("s1", "一")] });
  const next = host.propose({ label: "続き", after: base, edits: [title("続き")] });
  await settle();
  button(panel(), "あとで確認").click();
  await settle();
  button(document.querySelector(".pg-proposal-group:not(.pg-proposal-group-warn)")!, "差し戻す").click();
  await settle();
  expect([base, next].map((id) => host.tools.proposalStatus(id).status)).toEqual(["rejected", "base-rejected"]);
  // The continuation closed with its base, which the person sent back with it, so the whole chain went back.
  expect(notice()).toContain("「土台」、「続き」を差し戻しました。");
  expect(document.querySelector(".pg-notice-error")).toBeNull();
}, 30_000);

it("shows the revision of the proposal the person chose in a comparison after the accept it stopped, and applies it next", async () => {
  const first = host.propose({ label: "短くする", request: "短く", edits: [title("E1")] });
  const second = host.propose({ label: "強調する", request: "強調", edits: [title("E2")] });
  await settle();
  expect(reviewId()).toBe(first);
  choose(1);
  // The revision is on its way to the view when the person presses 反映.
  host.held = [];
  const revision = host.propose({ label: "強調を強める", request: "強調", proposalId: second, edits: [title("E2改")] });
  accept().click();
  await vi.waitFor(() => expect(host.held!.some((m) => (m as { kind: string }).kind === "reply")).toBe(true));
  host.release();
  await settle();
  expect(host.tools.proposalStatus(revision).status).toBe("pending");
  expect(banners()).toContain("反映しませんでした。押したときに AI の改訂が届いていたためです。");
  // The review now shows the revision in the column the person chose, and marks what it changed.
  expect([...document.querySelectorAll<HTMLInputElement>('.pg-review-choice input[type="radio"]')].map((r) => r.checked)).toEqual([
    false,
    true,
  ]);
  expect(document.querySelector(".pg-review-list")?.textContent).toContain("E2改");
  expect(document.querySelectorAll(".pg-review-card[data-revised]")).toHaveLength(1);
  accept().click();
  await settle();
  expect(host.tools.proposalStatus(revision).status).toBe("accepted");
  expect(text("title")).toBe("E2改");
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("draws the next review again on the document the notice's 元に戻す left, also when 反映 was pressed before it came", async () => {
  const notesNow = () => host.model.session.editor.deck.slides.map((slide) => slide.notes ?? "");
  const [first] = notesNow();
  const one = host.propose({ label: "一枚目のノート", edits: [notes("s1", "G1")] });
  const two = host.propose({ label: "二枚目のノート", edits: [notes("s2", "G2")] });
  await settle();
  expect(reviewId()).toBe(one);
  accept().click();
  await settle();
  expect(reviewId()).toBe(two);
  button(document.querySelector(".pg-notice")!, "元に戻す").click();
  accept().click();
  await settle();
  expect(notesNow()[0]).toBe(first);
  expect(host.tools.proposalStatus(two).status).toBe("pending");
  expect(banners()).toContain("反映しませんでした。押したときに文書が変わっていたためです。");
  // The review shows the proposal on the document as it is now, so the next press applies it.
  accept().click();
  await settle();
  expect(host.tools.proposalStatus(two).status).toBe("accepted");
  expect(notesNow()).toEqual([first, "G2"]);
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("opens no review for a proposal that cannot be applied when it arrives, as the playground does, and lists why", async () => {
  const result = host.tools.execute("propose_edits", {
    baseVersion: host.model.session.editor.version,
    label: "題の名前",
    edits: [{ type: "setElementProps", elementId: "title", props: { name: "AI の名前" } }],
  });
  const id = JSON.parse(result.content).proposalId as string;
  // The person's edit reaches the host before the view hears of the proposal.
  await host.edit([{ type: "setElementProps", elementId: "title", props: { name: "人の名前" } }]);
  host.postReview(id);
  host.postProposals();
  await settle();
  expect(host.tools.proposalStatus(id).status).toBe("needs-rebuild");
  expect(reviewId()).toBeUndefined();
  const card = [...document.querySelectorAll(".pg-proposal-stale")].find((node) => node.textContent?.includes("題の名前"))!;
  expect(card.textContent).toContain("今の文書には反映できません");
  host.tools.reject(id);
  host.postProposals();
  await settle();
}, 30_000);

it("closes a review that stopped applying once the person sends its proposal back", async () => {
  const id = host.propose({ label: "題を変える", edits: [title("F")] });
  await settle();
  expect(reviewId()).toBe(id);
  await host.edit([{ type: "setElementProps", elementId: "title", props: { name: "人が付けた名前" } }]);
  await settle();
  expect(banners()).toContain("今の文書には反映できません");
  button(panel(), "差し戻す").click();
  await settle();
  expect(host.tools.proposalStatus(id).status).toBe("rejected");
  expect(reviewId()).toBeUndefined();
  expect(notice()).toContain("「題を変える」を差し戻しました。");
}, 30_000);

it("swaps in a revision that arrives unable to apply, and sends back the revision on screen", async () => {
  const id = host.propose({ label: "題を変える", edits: [title("J1")] });
  await settle();
  expect(reviewId()).toBe(id);
  const result = host.tools.execute("propose_edits", {
    baseVersion: host.model.session.editor.version,
    proposalId: id,
    label: "題を短く",
    edits: [title("J")],
  });
  const revision = JSON.parse(result.content).proposalId as string;
  // The person's edit reaches the host before the view hears of the revision.
  await host.edit([{ type: "setElementProps", elementId: "title", props: { name: "人が書き直した名前" } }]);
  host.postReview(revision, id);
  host.postProposals();
  await settle();
  expect(host.tools.proposalStatus(revision).status).toBe("needs-rebuild");
  expect(reviewId()).toBe(revision);
  expect(banners()).toContain("今の文書には反映できません");
  button(panel(), "差し戻す").click();
  await settle();
  expect(host.tools.proposalStatus(revision).status).toBe("rejected");
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("tells the agent's revision of the other proposal of a comparison and keeps the person's choice on it", async () => {
  const first = host.propose({ label: "言い切る", request: "言い切り", edits: [title("H1")] });
  const second = host.propose({ label: "問いかける", request: "問い", edits: [title("H2")] });
  await settle();
  expect(reviewId()).toBe(first);
  choose(1);
  const revision = host.propose({ label: "問いを短く", request: "問い", proposalId: second, edits: [title("H2改")] });
  await settle();
  expect(reviewId()).toBe(first);
  expect(banners()).toContain("AI が「問いかける」を改訂しました（改訂1: 問いを短く）。");
  expect([...document.querySelectorAll<HTMLInputElement>('.pg-review-choice input[type="radio"]')].map((r) => r.checked)).toEqual([
    false,
    true,
  ]);
  // The revision is on screen, so it does not wait behind the review.
  expect(banners()).not.toContain("ほかに");
  accept().click();
  await settle();
  expect(host.tools.proposalStatus(revision).status).toBe("accepted");
  expect(text("title")).toBe("H2改");
}, 30_000);

it("keeps the rest of a comparison applying when the agent withdraws the proposal the review opened on", async () => {
  const first = host.propose({ label: "削る", request: "削り", edits: [title("I1")] });
  const second = host.propose({ label: "足す", request: "足し", edits: [title("I2")] });
  const waiting = host.propose({ label: "待つノート", edits: [notes("s2", "待つ")] });
  await settle();
  expect(reviewId()).toBe(first);
  host.tools.execute("withdraw_proposal", { proposalId: first, reason: "やめた" });
  await settle();
  expect(reviewId()).toBe(second);
  expect(banners()).toContain("AI が「削る」を取り下げました（やめた）。");
  expect(banners()).toContain("ほかに 1 件");
  expect(accept().disabled).toBe(false);
  accept().click();
  await settle();
  expect(text("title")).toBe("I2");
  expect(reviewId()).toBe(waiting);
  button(panel(), "差し戻す").click();
  await settle();
  expect(reviewId()).toBeUndefined();
}, 30_000);

it("goes on reviewing the rest of a comparison when a change of the document stops the proposal it opened on", async () => {
  const first = host.propose({ label: "題とノート", request: "まとめて", edits: [title("J1"), notes("s2", "J1")] });
  const second = host.propose({ label: "題だけ", request: "題", edits: [title("J2")] });
  await settle();
  expect(reviewId()).toBe(first);
  // The note of the second slide changes outside the view, which stops only the first proposal.
  await host.edit([notes("s2", "外の編集")]);
  await settle();
  expect(host.tools.proposalStatus(first).status).toBe("needs-rebuild");
  expect(reviewId()).toBe(second);
  expect(banners()).toContain("「題とノート」は今の文書には反映できなくなりました。");
  expect(accept().disabled).toBe(false);
  accept().click();
  await settle();
  expect(text("title")).toBe("J2");
  expect(reviewId()).toBeUndefined();
}, 30_000);

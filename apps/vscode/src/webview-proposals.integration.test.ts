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
  rejectProposal,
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

  constructor() {
    this.model = {
      images: Object.create(null),
      stagedImages: Object.create(null),
      measure: async () => [],
      decisions: new ProposalDecisions((id) => this.post({ kind: "accepting", id })),
      session: new DocumentSession(documentSdk(), deck(), async () => !this.failWrite, {
        onProposalClosed: () => this.postProposals(),
      }),
    };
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
      let result: Awaited<ReturnType<typeof decide>> = { ok: true };
      for (const id of ids) {
        result = await decide(model, id, "reject", () => rejectProposal(model, id, comment, effects));
        if (!result.ok) return result;
      }
      return result;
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

// @vitest-environment happy-dom
// The person edits in the view while the document changes in the extension host, such as by an agent's write. The view
// and the host talk by messages, so an edit can be on its way when the other change commits. The host here is the
// extension's own document, session and edit handler, with VS Code's undo stack kept by the test.
//
// The tests share one view, as the webview module starts once. Each opens its own document in it.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Operation,
} from "@ptica/extension-office/model";
import { DocumentSession } from "@ptica/host-tools";
import { beforeAll, beforeEach, expect, it, vi } from "vitest";
import type { Uri } from "vscode";
import { documentSdk } from "./extensions.ts";
import { ProposalDecisions } from "./proposal-decisions.ts";
import { type HostArgs, type Reply, type Request, replyError, type Snapshot } from "./protocol.ts";
import { encodeArchive, SlideDocument, type SlideEdit } from "./slide-document.ts";
import { applyViewEdit } from "./view-edit.ts";

const box = (id: string, text: string, y = 0) =>
  createTextBox(id, createFrame(0, y, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));
const deck = () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [box("a", "Hello"), box("b", "Other", 2000000)]), createSlide("s2", [box("c", "Second")]));
  return deck;
};
const plain = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const setText = (elementId: string, text: string): Operation => ({ type: "setElementProps", elementId, props: { text: plain(text) } });
const moveTo = (elementId: string, x: number): Operation => ({
  type: "setElementProps",
  elementId,
  props: { frame: createFrame(x, 0, 3000000, 1000000) },
});

class Host {
  document!: SlideDocument;
  session!: DocumentSession;
  readonly images = Object.create(null);
  readonly decisions = new ProposalDecisions();
  extensions: unknown;
  /** The edits that VS Code was told of, and how many of them are done. */
  edits: SlideEdit[] = [];
  done = 0;
  readonly requests: string[] = [];
  readonly #replies = new Map<number, (reply: Reply) => void>();
  #request = 0;

  /** Opens a new document, which the view shows in place of the one before. */
  async open(): Promise<void> {
    const version = this.session?.editor.version ?? 0;
    const path = { path: "/deck.ptica", toString: () => "/deck.ptica" } as Uri;
    const bytes = encodeArchive({ deck: documentSdk().storeDocument(deck()), images: {} });
    this.document = await SlideDocument.open(path, {
      read: async () => bytes,
      exists: async () => true,
      write: async () => {},
      remove: async () => {},
    });
    this.edits = [];
    this.done = 0;
    this.document.onEdit = (edit, merged) => {
      if (!merged) this.edits.splice(this.done++, Infinity, edit);
    };
    this.document.onRestore = (data) => this.#patch(() => this.session.ingest(data.deck));
    this.session = new DocumentSession(documentSdk(), this.document.data.deck, async (next, { mergeKey }) => {
      this.document.edit(next, this.images, mergeKey);
      return true;
    });
    // The view compares versions, so a new document goes on from the version of the one before.
    for (let i = this.session.editor.version; i <= version; i++) this.session.editor.transact({ operations: [notes(`v${i}`)] });
    this.document.edit(this.session.editor.deck, {});
    this.edits = [];
    this.done = 0;
  }
  snapshot(): Snapshot {
    const { editor } = this.session;
    return {
      deck: editor.deck,
      version: editor.version,
      images: {},
      accepting: null,
      extensions: this.extensions as Snapshot["extensions"],
      title: "deck",
      dirty: false,
      proposals: { items: [], rebuild: [], history: [] },
    };
  }
  /** Posts in order: each message reaches the view in a task of its own, as a webview's messages do. */
  post(message: unknown): void {
    setTimeout(() => window.dispatchEvent(new MessageEvent("message", { data: message })));
  }
  #patch(change: () => readonly Operation[]): void {
    const baseVersion = this.session.editor.version;
    const operations = change();
    if (operations.length)
      this.post({ kind: "patch", patch: { baseVersion, version: this.session.editor.version, operations, images: {} } });
  }
  /** A change that is not the person's, such as an agent's write. The view hears of it later. */
  async commit(operations: Operation[], { as = "patch" }: { as?: "patch" | "state" } = {}): Promise<void> {
    const baseVersion = this.session.editor.version;
    await this.session.apply(operations, baseVersion);
    if (as === "state") this.post({ kind: "state", state: this.snapshot() });
    else this.post({ kind: "patch", patch: { baseVersion, version: this.session.editor.version, operations, images: {} } });
  }
  /** A request of the extension host to the view, with the reply or the error of the view. */
  ask(method: string): Promise<unknown> {
    const id = ++this.#request;
    const reply = new Promise<unknown>((resolve, reject) =>
      this.#replies.set(id, (message) =>
        message.error === undefined ? resolve(message.value) : reject(Object.assign(new Error(message.error), { code: message.code })),
      ),
    );
    this.post({ kind: "request", id, method });
    return reply;
  }
  async receive(message: Request | Reply): Promise<void> {
    if (message.kind === "reply") {
      this.#replies.get(message.id)?.(message);
      return;
    }
    this.requests.push(message.method);
    try {
      this.post({ kind: "reply", id: message.id, value: await this.#handle(message) });
    } catch (error) {
      this.post({ kind: "reply", id: message.id, ...replyError(error) });
    }
  }
  async #handle({ method, args, extensions }: Request): Promise<unknown> {
    if (method === "state") {
      this.extensions = extensions;
      return this.snapshot();
    }
    if (method === "ready") return true;
    if (method === "transact") return applyViewEdit(this, args as HostArgs<"transact">, () => {});
    if (method === "undo") {
      if (this.done) this.edits[--this.done]!.undo();
      return true;
    }
    throw new Error(`The test host does not handle ${method}.`);
  }
  text(id: string): string | undefined {
    return textOf(this.session.editor.deck, id);
  }
  frameX(id: string): number | undefined {
    return elementOf(this.session.editor.deck, id)?.frame.x;
  }
}
const notes = (text: string): Operation => ({ type: "setSlideProps", slideId: "s2", props: { notes: text } });
type Stored = DocumentSession["editor"]["deck"];
const elementOf = (deck: Stored, id: string) => deck.slides.flatMap((slide) => slide.elements).find((element) => element.id === id);
function textOf(deck: Stored, id: string): string | undefined {
  const element = elementOf(deck, id);
  if (element?.type !== "shape") return undefined;
  return element.text?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");
}

const host = new Host();
Object.assign(globalThis, {
  acquireVsCodeApi: () => ({ postMessage: (message: Request) => setTimeout(() => void host.receive(message)) }),
});

/** Lets every message on its way arrive, every reply come back and a view that waits for the person look again. */
const settle = () => new Promise((resolve) => setTimeout(resolve, 120));
const shape = (id: string) => document.querySelector<HTMLElement>(`.pg-canvas .cx-element[data-element-id="${id}"]`)!;
/** The text that the view draws, without the zero-width space that keeps an empty line's height. */
const shown = (id: string) => shape(id)?.querySelector(".cx-text")?.textContent?.replaceAll("\u200b", "");
const editable = () => document.querySelector<HTMLElement>('.pg-canvas [contenteditable="true"]');
const errors = () => document.querySelector("#error span")?.textContent ?? "";
const pointer = (type: string, target: Element, x: number) =>
  target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10 }));
/** Starts editing the text of a shape, with the caret at its end. */
function edit(id: string): void {
  pointer("pointerdown", shape(id), 5);
  pointer("pointerup", shape(id), 5);
  document.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  expect(editable()).not.toBeNull();
}
/** Types a character at the caret, as a key does. */
function type(text: string): void {
  editable()!.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: text, bubbles: true, cancelable: true }));
}

/** Ends a composition with the text, which happy-dom's event does not carry. */
function compose(data: string): void {
  editable()!.dispatchEvent(Object.defineProperty(new CompositionEvent("compositionend", { bubbles: true }), "data", { value: data }));
}

// Loading the view with the Office extension and drawing its canvas in happy-dom takes about a second alone, and several
// times that under the concurrent load of a full check.
beforeAll(async () => {
  // happy-dom has no font loading, which the view watches to draw again.
  Object.defineProperty(document, "fonts", { value: Object.assign(new EventTarget(), { ready: Promise.resolve() }), configurable: true });
  document.body.dataset.layout = "canvas";
  document.body.innerHTML = '<div id="app"></div><div id="error"></div>';
  await host.open();
  await import("./webview.ts");
  await vi.waitFor(() => expect(shown("a")).toBe("Hello"), { timeout: 20_000 });
}, 30_000);

beforeEach(async () => {
  if (editable()) editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  await settle();
  await host.open();
  host.post({ kind: "state", state: host.snapshot() });
  await settle();
  expect([shown("a"), shown("b")]).toEqual(["Hello", "Other"]);
  host.requests.length = 0;
});

it.each(["patch", "state"] as const)("keeps typing that crosses a change of another element, sent as a %s", async (as) => {
  edit("a");
  const committed = host.commit([setText("b", "By the agent")], { as });
  type("1");
  type("2");
  await committed;
  await settle();
  type("3");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello123", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["Hello123", "By the agent"]);
  expect(errors()).toBe("");
});

it("keeps what the person types over a change of the same text, and the change of the shape's place", async () => {
  edit("a");
  const committed = host.commit([setText("a", "A much longer text of the agent"), moveTo("a", 500000)]);
  type("1");
  await committed;
  await settle();
  type("2");
  await settle();
  expect(host.text("a")).toBe("Hello12");
  expect(host.frameX("a")).toBe(500000);
  expect(shown("a")).toBe("Hello12");
  expect(errors()).toBe("");
});

it("keeps the caret in the middle of a text while other changes arrive", async () => {
  edit("a");
  for (let i = 0; i < 3; i++)
    editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", bubbles: true, cancelable: true }));
  type("1");
  const first = host.commit([setText("b", "First")]);
  type("2");
  await first;
  await settle();
  const second = host.commit([setText("a", "The agent's")], { as: "state" });
  type("3");
  await second;
  await settle();
  type("4");
  await settle();
  expect(host.text("a")).toBe("He1234llo");
  expect(host.text("b")).toBe("First");
});

it("says once that an edit lost its shape, and keeps the edits of others", async () => {
  edit("a");
  const committed = host.commit([{ type: "deleteElement", elementId: "a" }]);
  type("1");
  type("2");
  await committed;
  await settle();
  expect(host.text("a")).toBeUndefined();
  expect(shape("a")).toBeNull();
  expect(errors()).toBe("編集していたものがほかの変更で削除されたため、その編集は反映されませんでした。");
  const version = host.session.editor.version;
  edit("b");
  type("!");
  await settle();
  expect([host.text("b"), host.session.editor.version]).toEqual(["Other!", version + 1]);
});

it("makes one undo step of typing, and undoes only the typing after another change", async () => {
  edit("a");
  for (const character of "ab") {
    type(character);
    await settle();
  }
  expect([host.text("a"), host.done]).toEqual(["Helloab", 1]);
  const committed = host.commit([setText("b", "By the agent")]);
  type("c");
  await committed;
  await settle();
  type("d");
  await settle();
  expect([host.text("a"), host.done]).toEqual(["Helloabcd", 3]);
  editable()!.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Helloab", "By the agent"]);
  expect(shown("a")).toBe("Helloab");
});

it("holds a change until a drag ends, and then has the drag and the change", async () => {
  pointer("pointerdown", shape("a"), 10);
  pointer("pointermove", shape("a"), 60);
  await host.commit([setText("a", "By the agent"), setText("b", "By the agent")]);
  await settle();
  expect(shown("b")).toBe("Other");
  pointer("pointermove", shape("a"), 110);
  pointer("pointerup", shape("a"), 110);
  await settle();
  expect(host.frameX("a")).toBeGreaterThan(0);
  expect([host.text("a"), host.text("b")]).toEqual(["By the agent", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["By the agent", "By the agent"]);
  expect(errors()).toBe("");
});

it("holds a change until a composition ends, and then has the composed text and the change", async () => {
  edit("a");
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  await host.commit([setText("a", "By the agent"), setText("b", "By the agent")], { as: "state" });
  await settle();
  expect(shown("b")).toBe("Other");
  compose("変換");
  await settle();
  type("!");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello変換!", "By the agent"]);
  expect([shown("a"), shown("b")]).toEqual(["Hello変換!", "By the agent"]);
});

it("drops an edit that the host does not take, and keeps the one after it", async () => {
  const propose = host.session.editor.propose.bind(host.session.editor);
  vi.spyOn(host.session.editor, "propose").mockImplementationOnce((input) => ({ ...propose(input), preview: null, operations: null }));
  edit("a");
  type("1");
  document.dispatchEvent(new Event("selectionchange"));
  edit("b");
  type("2");
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello", "Other2"]);
  expect([shown("a"), shown("b")]).toEqual(["Hello", "Other2"]);
});

it("lets a write that is not the person's wait for a drag, and gives up on a composition that lasts", async () => {
  pointer("pointerdown", shape("a"), 10);
  pointer("pointermove", shape("a"), 60);
  let ready = false;
  const waiting = host.ask("flush").then(() => (ready = true));
  await settle();
  expect([ready, await host.ask("auto_save_ready")]).toEqual([false, false]);
  pointer("pointerup", shape("a"), 60);
  await waiting;
  // The drag has reached the host by then.
  expect(host.frameX("a")).toBeGreaterThan(0);

  edit("b");
  editable()!.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  const now = performance.now.bind(performance);
  let skipped = 0;
  vi.spyOn(performance, "now").mockImplementation(() => now() + skipped);
  const refused = expect(host.ask("flush")).rejects.toMatchObject({ code: "editor-busy" });
  await settle();
  skipped = 60_000;
  await refused;
  vi.restoreAllMocks();
  compose("");
});

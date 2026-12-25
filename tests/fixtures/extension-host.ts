// The extension host of a view of the VS Code extension, for tests that run the view in happy-dom: the extension's own open
// document and edit handler, with VS Code's undo stack kept here. The view and the host talk by messages.
import type { Operation } from "@ptica/extension-office/model";
import type { DocumentSession } from "@ptica/host-tools";
import type { Uri, WebviewPanel } from "vscode";
import { documentSdk } from "../../apps/vscode/src/extensions.ts";
import {
  createModel,
  createView,
  type DocumentView,
  type OpenDocument,
  showVersion,
  snapshot,
  tellFileRead,
} from "../../apps/vscode/src/open-documents.ts";
import { type HostArgs, type Reply, type Request, replyError } from "../../apps/vscode/src/protocol.ts";
import { encodeArchive, SlideDocument, type SlideEdit } from "../../apps/vscode/src/slide-document.ts";
import { applyViewEdit } from "../../apps/vscode/src/view-edit.ts";

export class ExtensionHost {
  model!: OpenDocument;
  view!: DocumentView;
  readonly panel = { webview: { postMessage: (message: unknown) => this.post(message) } } as unknown as WebviewPanel;
  /** The edits that VS Code was told of, and how many of them are done. */
  edits: SlideEdit[] = [];
  done = 0;
  readonly requests: string[] = [];
  /** Why the document does not open, until it does. */
  unopened: Error | undefined;
  hasGitVersion = false;
  /** Whether an agent can reach the documents, and the files that a setup would leave as they are. */
  agentConnected = true;
  preserved: string[] = [];
  /** Where the person was, as the view told the extension, and as VS Code keeps it for the tab. */
  readonly places: HostArgs<"keepPlace">[] = [];
  tabState: Record<string, string> | undefined;
  readonly #replies = new Map<number, (reply: Reply) => void>();
  #request = 0;
  #file: Uint8Array = new Uint8Array();

  /** Opens a new document, which the view shows in place of the one before. */
  async open(deck: Parameters<ReturnType<typeof documentSdk>["storeDocument"]>[0]): Promise<void> {
    const path = { path: "/deck.ptica", toString: () => "/deck.ptica" } as Uri;
    this.#file = encodeArchive({ deck: documentSdk().storeDocument(deck), images: {} });
    const document = await SlideDocument.open(path, {
      read: async () => this.#file,
      exists: async () => true,
      write: async () => {},
      remove: async () => {},
    });
    // The view compares versions, so a new document goes on from the version of the one before.
    this.model = createModel(document, { initialVersion: this.model ? this.session.editor.version + 1 : 0 });
    document.onEdit = (edit, merged) => {
      if (!merged) this.edits.splice(this.done++, Infinity, edit);
    };
    document.onRestore = (data) => showVersion(this.model, data);
    this.edits = [];
    this.done = 0;
    this.view = createView(this.panel);
    this.model.views.add(this.view);
  }
  /** Another program writes the file while the document has no unsaved edits. */
  async changeFile(deck: Parameters<ReturnType<typeof documentSdk>["storeDocument"]>[0]): Promise<void> {
    this.#file = encodeArchive({ deck: documentSdk().storeDocument(deck), images: {} });
    if ((await this.model.document.reload()) === "read") tellFileRead(this.model);
  }
  get session(): DocumentSession {
    return this.model.session;
  }
  /** Posts in order: each message reaches the view in a task of its own, as a webview's messages do. */
  post(message: unknown): void {
    setTimeout(() => window.dispatchEvent(new MessageEvent("message", { data: message })));
  }
  /** A change that is not the person's, such as one of the file. The view hears of it later, by itself or with the document. */
  async commit(operations: Operation[], { as = "patch" }: { as?: "patch" | "state" } = {}): Promise<void> {
    if (as === "state") this.model.views.clear();
    await this.session.apply(operations, this.session.editor.version);
    if (as === "patch") return;
    this.model.views.add(this.view);
    this.post({ kind: "state", state: snapshot(this.model, this.view) });
  }
  /** An agent's write, which waits for the person as the extension lets it. */
  async write(edits: unknown[], baseVersion = this.session.editor.version): Promise<string> {
    const settle = async () => void (await this.ask("flush", { agent: true }));
    const outcome = await this.session.run("edit_deck", { baseVersion, title: "Agent", edits }, { settle });
    if (!outcome.ok) throw outcome.error;
    return (outcome.value as { changeId: string }).changeId;
  }
  /** A request of the extension host to the view, with the reply or the error of the view. */
  ask(method: string, args?: unknown): Promise<unknown> {
    const id = ++this.#request;
    const reply = new Promise<unknown>((resolve, reject) =>
      this.#replies.set(id, (message) =>
        message.error === undefined ? resolve(message.value) : reject(Object.assign(new Error(message.error), { code: message.code })),
      ),
    );
    this.post({ kind: "request", id, method, args });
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
  async #handle({ method, args }: Request): Promise<unknown> {
    if (method === "state") {
      if (this.unopened) throw this.unopened;
      return snapshot(this.model, this.view, true);
    }
    if (method === "reopen" || method === "openGitVersion") {
      if (method === "openGitVersion") this.unopened = undefined;
      this.post({ kind: "reopened" });
      return true;
    }
    if (method === "hasGitVersion") return this.hasGitVersion;
    if (method === "log" || method === "showLog") return true;
    if (method === "ready") return true;
    if (method === "transact") return applyViewEdit(this.model, args as HostArgs<"transact">, this.view);
    if (method === "undoLatest" && (args as HostArgs<"undoLatest">).version !== this.session.editor.version) return false;
    if (method === "undo" || method === "undoLatest") {
      if (this.done) this.edits[--this.done]!.undo();
      return true;
    }
    if (method === "agentConnected") return this.agentConnected;
    if (method === "connectionFiles") return [{ path: ".mcp.json", exists: false }];
    if (method === "connectAgent") {
      this.agentConnected = true;
      this.post({ kind: "agent_connection" });
      return { preserved: this.preserved };
    }
    if (method === "keepChoice") return true;
    if (method === "keepPlace") {
      this.places.push(args as HostArgs<"keepPlace">);
      return true;
    }
    if (method === "changes") return this.session.changes.list();
    if (method === "compareChange") return this.session.changes.compare((args as HostArgs<"compareChange">).id) ?? null;
    throw new Error(`The test host does not handle ${method}.`);
  }
  text(id: string): string | undefined {
    return textOf(this.session.editor.deck, id);
  }
  frameX(id: string): number | undefined {
    return elementOf(this.session.editor.deck, id)?.frame.x;
  }
}
type Stored = DocumentSession["editor"]["deck"];
const elementOf = (deck: Stored, id: string) => deck.slides.flatMap((slide) => slide.elements).find((element) => element.id === id);
function textOf(deck: Stored, id: string): string | undefined {
  const element = elementOf(deck, id);
  if (element?.type !== "shape") return undefined;
  return element.text?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n");
}

/**
 * Lets every message on its way arrive and every reply come back. A message takes a task, and a request that leads to
 * another one takes several, so this waits in many short steps: on a busy machine one long wait can end after few tasks.
 */
export async function settle(): Promise<void> {
  for (let step = 0; step < 30; step++) await new Promise((resolve) => setTimeout(resolve, 4));
}

/** Gives the view the message API of VS Code, answered by `host`. */
export function connectView(host: ExtensionHost): void {
  // happy-dom has no font loading, which the view watches to draw again.
  Object.defineProperty(document, "fonts", { value: Object.assign(new EventTarget(), { ready: Promise.resolve() }), configurable: true });
  Object.assign(globalThis, {
    acquireVsCodeApi: () => ({
      postMessage: (message: Request) => setTimeout(() => void host.receive(message)),
      getState: () => host.tabState,
      setState: (state: Record<string, string>) => {
        host.tabState = { ...state };
      },
    }),
  });
}

import { createDocumentEditor, failureAdvice, getFontChoices, KeyTable, transactionError, whenPersonIdle } from "@ptica/canvas";
import { Editor as BasicEditor, type Deck as StoredDeck } from "@ptica/core";
import { OperationError } from "@ptica/core/app-api";
import {
  type AgentConnection,
  type EditorChangeEvent,
  type EditorChangeSource,
  type FailureOptions,
  FILE_ADVICE,
  pageMessage,
  StandardEditor,
  type StandardEditorOptions,
  type ViewStorage,
} from "@ptica/editor-ui";
import type { Editor, EditorOptions, ImageAsset, Operation } from "@ptica/extension-office/model";
import { MirroredDocument, type ViewUpdate } from "@ptica/host-tools";
import { prepareImportedTables } from "@ptica/renderer/adapter";
import { base64 } from "./base64.ts";
import { vscodeEditorUi } from "./editor-ui.ts";
import { HOST_ADVICE, HOST_FAILURES } from "./host-failures.ts";
import { imageMetadata, prepareImage } from "./mcp-image.ts";
import { inspectView, layoutView, measureView, renderView } from "./mcp-view.ts";

import {
  type DocumentPatch,
  type ExportedFile,
  type FailedOperation,
  type HostArgs,
  type HostCall,
  type HostEvent,
  type HostMethod,
  type HostResult,
  hostResult,
  replyError,
  type Snapshot,
  type ToHost,
  type ViewArgs,
  type ViewCall,
  type ViewMethod,
  type ViewResult,
  viewCall,
  viewError,
  viewReceives,
} from "./protocol.ts";
import { RenderCache } from "./render-cache.ts";
import { focusOnlyInUse, takeFocusOfTab } from "./view-focus.ts";

declare function acquireVsCodeApi(): {
  postMessage(message: unknown): void;
  /** The state of the tab, which a reload of the window keeps. */
  getState(): Choices | undefined;
  setState(state: Choices): void;
};
const vscode = acquireVsCodeApi();
focusOnlyInUse(window, focusSlide);
takeFocusOfTab(window);
const editorUi = vscodeEditorUi();
const { sdk } = editorUi;
const extensions = sdk.extensions;
/** Makes the Editor with the SDK's configuration for a document that the view opens in place of the one it shows. */
function documentEditor(deck: StoredDeck): Editor {
  return createDocumentEditor(deck, {
    document,
    createEditor: (stored, options) => createEditor(stored, sdk.editorOptions(options)),
  });
}
/** The requests of the view to the extension host, by their IDs, until they have replies. */
const calls = {
  sequence: 0,
  pending: new Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>(),
};
/** The editor of the view, which the first document creates. */
let ui: StandardEditor | undefined;
/** The document of the extension host that the view shows, and the edits of the view on their way to it. */
const sync: {
  /** The host's document with the person's edits that it does not have yet. The first document creates it. */
  document: MirroredDocument | undefined;
  /** The edits of the view in their order, and the requests that must come after them. */
  chain: Promise<void>;
  /** The last snapshot of the host, until the view shows its document. */
  snapshot: Snapshot | undefined;
  /** Applies operations from the host to the editor without sending them back. */
  receivePatch: ((operations: readonly Operation[]) => void) | undefined;
  /** Images arrived that the canvas does not have. */
  newImages: boolean;
  /** The version that the last undo or redo of the host made, until the view shows it. */
  restored: number | undefined;
} = {
  document: undefined,
  chain: Promise.resolve(),
  snapshot: undefined,
  receivePatch: undefined,
  newImages: false,
  restored: undefined,
};
/**
 * The person composes text or drags. What the host sends waits for that to end, since showing it would cut the input
 * short, and so do the writes and the exports that ask with flush.
 */
const personBusy = () => ui?.personBusy ?? false;
/** The width in CSS pixels at which the canvas shows a slide at 100%. */
const SLIDE_WIDTH = 960;
/** The person connects an agent from the editor. The extension host writes the settings and tells when one is connected. */
const connection: AgentConnection & { readonly listeners: Set<() => void> } = {
  listeners: new Set(),
  subscribe: (listener) => {
    connection.listeners.add(listener);
    return () => connection.listeners.delete(listener);
  },
  connected: () => call("agentConnected"),
  files: () => call("connectionFiles"),
  connect: async () => {
    const { preserved } = await call("connectAgent");
    const kept = preserved.length ? `変更されていたファイルは残しました（${preserved.join("、")}）。` : "";
    ui?.notify({
      text: `設定を書き込みました。${kept}AI のアプリで MCP をつなぎ直してください。`,
      actions: [{ label: "詳しい記録", run: () => void call("showLog") }],
    });
  },
};
/** The changes that agents made, which the extension host keeps. */
const changes: EditorChangeSource & { readonly listeners: Set<(event: EditorChangeEvent) => void> } = {
  connection,
  listeners: new Set(),
  subscribe: (listener) => {
    changes.listeners.add(listener);
    return () => changes.listeners.delete(listener);
  },
  list: () => call("changes"),
  compare: async (id) => (await call("compareChange", { id })) ?? undefined,
  undoLatest: (version) => {
    sync.document?.endRun();
    const run = sync.chain.then(() => (!personBusy() && sync.document?.latest === version ? call("undoLatest", { version }) : false));
    sync.chain = run.then(
      () => {},
      () => {},
    );
    return run;
  },
};
const receivedImages: Record<string, Uint8Array> = Object.create(null);
const encodedImages = new WeakMap<Uint8Array, string>();
const pngCache = new RenderCache<string>();
function invalidatePng(): void {
  pngCache.clear();
}
document.fonts.addEventListener("loadingdone", invalidatePng);
const styleObserver = new MutationObserver(invalidatePng);
styleObserver.observe(document.head, { subtree: true, childList: true, characterData: true, attributes: true });
styleObserver.observe(document.body, { attributes: true });
styleObserver.observe(document.documentElement, { attributes: true });
function assetUrl(asset: ImageAsset): string {
  const data = receivedImages[asset.id] ?? ui?.canvas.images.bytes(asset.id);
  if (!data) throw new Error(`Image data is missing: ${asset.id}`);
  let encoded = encodedImages.get(data);
  if (encoded === undefined) {
    encoded = base64(data);
    encodedImages.set(data, encoded);
  }
  return `data:${asset.mimeType};base64,${encoded}`;
}
const root = document.getElementById("app")!;
/** The keys that turn the slides while nothing on the slide takes them. */
const slideKeys = new KeyTable({ previous: [{ key: "ArrowUp" }], next: [{ key: "ArrowDown" }] });
root.addEventListener("keydown", (event) => {
  const { key, target } = event;
  if (!ui || !(target instanceof Element)) return;
  const { canvas } = ui;
  const { state } = canvas;
  const turn = slideKeys.find(event);
  if (
    turn &&
    !event.defaultPrevented &&
    !event.isComposing &&
    !state.selection.length &&
    state.mode.kind !== "text" &&
    state.mode.kind !== "draw" &&
    state.gesture === null &&
    target.matches(".pg-canvas") &&
    canvas.view.layout.surface.contains(target)
  ) {
    event.preventDefault();
    event.stopPropagation();
    canvas.selectSlide(state.slideIndex + (turn === "previous" ? -1 : 1));
    return;
  }
  if (
    (event.ctrlKey || event.metaKey) &&
    event.shiftKey &&
    !event.altKey &&
    key.toLowerCase() === "v" &&
    state.mode.kind === "text" &&
    target.closest('[contenteditable="true"]')
  ) {
    // Stop the key from going on to VS Code, so that Chromium's paste without formatting reaches the editing area.
    event.stopPropagation();
  }
  const field = target.closest<HTMLElement>('input, textarea, [contenteditable="true"]');
  if (field && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey && !event.isComposing && key.toLowerCase() === "a") {
    // VS Code answers the key with a selection of its own, which arrives after the first characters typed next and takes
    // them with it. So the view selects the text itself, and the key does not go on to VS Code.
    event.preventDefault();
    event.stopPropagation();
    if (field instanceof HTMLInputElement || field instanceof HTMLTextAreaElement) field.select();
    else document.execCommand("selectAll");
  }
});
const post = (message: ToHost) => vscode.postMessage(message);
function call<M extends HostMethod>(method: M, ...[args]: HostArgs<M> extends undefined ? [] : [HostArgs<M>]): Promise<HostResult<M>> {
  const id = ++calls.sequence;
  // TypeScript does not relate the arguments of a generic method to the method, so the call takes its type here.
  const request = { method, args } as HostCall;
  return new Promise((resolve, reject) => {
    calls.pending.set(id, {
      resolve: (value) => {
        try {
          resolve(hostResult(method, value));
        } catch (error) {
          reject(error as Error);
        }
      },
      reject,
    });
    post({ kind: "request", id, ...request, extensions: extensions.capabilities() });
  });
}
/** Writes a failure to the log of the extension. An answer about the log itself would only fail again. */
function writeLog(what: string, error: unknown): void {
  const { error: message = "", code } = replyError(error);
  call("log", { what, message, ...(code !== undefined && { code }) }).catch((reason: unknown) => console.error(what, error, reason));
}
/** Tells that `what` could not be done. Before there is an editor, that keeps the document from opening. */
function showFailure(what: string, error: unknown, options?: FailureOptions): void {
  if (ui) ui.showFailure(what, error, options);
  else showUnopened(error);
}
/** The grounds of the editor, which the page shows until the document opens. */
const frame = [...root.childNodes];
/** What the person chose on the page of a document that does not open, until they see what came of it. */
let chosen: "again" | "git" | undefined;
/** Tells in place of the editor why the document does not open, and offers what can help. */
function showUnopened(error: unknown): void {
  const what = "この文書を開けませんでした";
  writeLog(what, error);
  const choose = (choice: "again" | "git") => () => {
    chosen = choice;
    root.replaceChildren(...frame);
    void call(choice === "again" ? "reopen" : "openGitVersion").catch(showUnopened);
  };
  const place = document.createElement("div");
  place.className = "ptica-editor pg-theme";
  place.setAttribute("role", "alert");
  place.append(
    pageMessage(document, {
      title: what,
      text:
        failureAdvice(error, FILE_ADVICE, HOST_ADVICE) ?? "もう一度開いてください。それでも開けないときは、詳しい記録を確かめてください。",
      actions: [
        { label: "もう一度開く", run: choose("again") },
        { label: "Git の前の版を開く", run: choose("git") },
        { label: "詳しい記録", run: () => void call("showLog") },
      ],
    }),
  );
  const [reopen, git] = place.querySelectorAll("button");
  // The Git extension can take a while to start, and the file can be new to Git.
  git!.hidden = true;
  call("hasGitVersion").then(
    (has) => {
      git!.hidden = !has;
    },
    (reason: unknown) => writeLog("Cannot look for a version in Git", reason),
  );
  root.replaceChildren(place);
  // The keyboard goes back to where the person chose.
  if (chosen) reopen!.focus();
  chosen = undefined;
}
function receiveImages(images: Record<string, Uint8Array>): void {
  if (!Object.keys(images).length) return;
  Object.assign(receivedImages, images);
  sync.newImages = true;
  invalidatePng();
}
/** Waits for the person while a change of the host waits to be shown, so that an idle view does no work. */
let waiting: ReturnType<typeof setInterval> | undefined;
/** Shows what the host changed, with the person's edits on top, once the person neither composes text nor drags. */
function catchUp(): void {
  const { document: mirror } = sync;
  if (!mirror || !ui) return;
  if (personBusy()) {
    waiting ??= setInterval(catchUp, 30);
    return;
  }
  clearInterval(waiting);
  waiting = undefined;
  const before = ui.canvas.editor.deck;
  const update = mirror.catchUp(before);
  if (update) show(mirror, update);
  if (sync.restored !== undefined && sync.restored <= mirror.version) {
    if (update) ui.canvas.showChange(before);
    sync.restored = undefined;
  }
  const state = sync.snapshot;
  sync.snapshot = undefined;
  if (state) installRest(state);
  tellLost(mirror);
  if (mirror.behind) readState();
}
function show(mirror: MirroredDocument, { deck, operations }: ViewUpdate): void {
  // The canvas takes new images only when it opens a document.
  if (operations && !sync.newImages)
    try {
      sync.receivePatch!(operations as Operation[]);
      return;
    } catch (error) {
      console.warn("The change could not be shown as an edit:", error);
    }
  sync.newImages = false;
  const { canvas } = ui!;
  canvas.setDocument(documentEditor(deck as StoredDeck), receivedImages, { preserveView: true });
  mirror.opened(canvas.editor.deck);
}
/** An edit that no longer fits the document after another change, such as one of a deleted shape, is left out. The person hears of it once. */
function tellLost(mirror: MirroredDocument): void {
  if (!mirror.takeLost()) return;
  showFailure("一部の編集を反映できませんでした", new OperationError("concurrent-edit", "An edit no longer fits the document."), {
    advice: { "concurrent-edit": "ほかの変更と重なりました。文書を確かめて、足りない編集をやり直してください。" },
  });
}
/** Asks the host for the whole document, when what the view has does not follow from its changes. */
function readState(): void {
  void call("state")
    .then(install)
    .catch((error: unknown) => showFailure("文書を読み込めませんでした", error));
}
function install(state: Snapshot): void {
  extensions.assertCapabilities(state.extensions);
  receiveImages(state.images);
  if (ui && sync.document) {
    // The host sends its documents in their order, but a snapshot that waits outlives the ones before it.
    if (state.version < Math.max(sync.snapshot?.version ?? -Infinity, sync.document.latest)) return;
    sync.snapshot = state;
    sync.document.receive({ version: state.version, deck: state.deck });
    catchUp();
    return;
  }
  open(state);
  installRest(state);
}
/** Runs a request once the host has the edits made so far. */
const afterEdits = <T>(run: () => Promise<T>): Promise<T> => sync.chain.then(run);
type Choices = Record<string, string>;
/** What the person chose, as the extension host kept it when this view opened. */
const kept = (name: "viewChoices" | "fileChoices") => JSON.parse(document.body.dataset[name] ?? "{}") as Choices;
/** The host keeps a choice for the views that open later. Only this view has it when that fails, which costs the person nothing now. */
const viewStorage = (choices: Choices, method: "keepChoice" | "keepPlace", keep?: () => void): ViewStorage => ({
  getItem: (key) => choices[key] ?? null,
  setItem: (key, value) => {
    choices[key] = value;
    keep?.();
    void call(method, { key, value }).catch((error: unknown) => writeLog("Cannot keep a choice for the view", error));
  },
});
/** Of two tabs with the document, each comes back where it was itself. */
const place = { ...kept("fileChoices"), ...vscode.getState() };
/** Creates the editor of the view with the first document. */
function open(state: Snapshot): void {
  const options: StandardEditorOptions = {
    ...editorUi,
    deck: state.deck,
    images: receivedImages,
    width: SLIDE_WIDTH,
    title: state.title,
    fitToViewport: true,
    failureAdvice: HOST_ADVICE,
    log: { write: writeLog, open: () => void call("showLog") },
    createEditor,
    viewStorage: viewStorage(kept("viewChoices"), "keepChoice"),
    documentViewStorage: viewStorage(place, "keepPlace", () => vscode.setState(place)),
    files: {
      owner: "application",
      conflict: {
        read: async (id) => (await call("fileContent", { id })) ?? undefined,
        take: (id) => afterEdits(() => call("takeFile", { id })),
        overwrite: (id) => afterEdits(() => call("overwriteFile", { id })),
      },
      loadDocumentSource: async () => (await call("loadDocumentSource")) ?? undefined,
      download: (data, name) => afterEdits(() => call("download", { data, name })),
      exportPptx: async () => (await afterEdits(() => call("exportPptx"))) ?? undefined,
      exportOther: async () => (await afterEdits(() => call("exportOther"))) ?? undefined,
    },
    keys: {
      opensKeyList: true,
      groups: [
        { title: "文書", rows: [{ keys: [{ key: "s", mod: true }], action: "保存" }] },
        { title: "見え方", rows: [{ keys: slideKeys.presses(), action: "前、次のスライド", when: "何も選んでいないとき" }] },
      ],
    },
  };
  ui = new StandardEditor(root, options);
  ui.followChanges(changes);
  sync.document = new MirroredDocument(state.version, ui.canvas.editor.deck);
  sync.newImages = false;
}
/** Shows what a snapshot holds besides the document, once the view shows the document. */
function installRest(state: Snapshot): void {
  // The header does not name the document, since the tab does. The page does, for a screen reader.
  document.title = state.title;
  ui?.setFileState(state);
}
function createEditor(deck: StoredDeck, options: EditorOptions): Editor {
  let receiving = false;
  class MirrorEditor extends BasicEditor {
    override undo(): null {
      sync.document?.endRun();
      sync.chain = sync.chain
        .then(async () => {
          await call("undo");
        })
        .catch((error: unknown) => showFailure("元に戻せませんでした", error));
      return null;
    }
    override redo(): null {
      sync.document?.endRun();
      sync.chain = sync.chain
        .then(async () => {
          await call("redo");
        })
        .catch((error: unknown) => showFailure("やり直せませんでした", error));
      return null;
    }
    override get canUndo(): boolean {
      return true;
    }
    override get canRedo(): boolean {
      return true;
    }
  }
  // The editor holds the stored form of the document: basic values with the data of the extensions.
  const editor = new MirrorEditor(deck, {
    ...options,
    historyLimit: 0,
    deriveOperations: (next, changes, previous) => (receiving ? [] : (options.deriveOperations?.(next, changes, previous) ?? [])),
  });
  sync.receivePatch = (operations) => {
    receiving = true;
    try {
      const result = editor.transact({ operations: [...operations], origin: "external" });
      if (!result.ok) throw transactionError(result.errors);
    } finally {
      receiving = false;
    }
  };
  editor.subscribe((event) => {
    if (receiving || !sync.document) return;
    const images: Record<string, Uint8Array> = {};
    for (const op of event.operations)
      if (op.type === "insertAsset") {
        const data = ui?.canvas.images.bytes(op.asset.id);
        if (data) {
          images[op.asset.id] = data;
          // StandardEditor clones receivedImages into its own ImageStore; keep local inserts here so setDocument preserves them.
          receivedImages[op.asset.id] = data;
        }
      }
    // Changes with the same mergeKey, such as typing in one text, make one step of undo in the host. The host merges the
    // calls that it gets, and changes that wait for the same call go in it.
    if (sync.document.edited(event.operations, { mergeKey: event.mergeKey, images }))
      sync.chain = sync.chain.then(sendEdit).catch((error: unknown) => showFailure("編集を反映できませんでした", error));
  });
  return editor;
}
/**
 * Sends the oldest edit of the view that the host does not have. When another change commits first, the host refuses the
 * edit, and it goes again, rebased on that change.
 */
async function sendEdit(): Promise<void> {
  const mirror = sync.document!;
  for (;;) {
    const edit = mirror.next();
    if (!edit) {
      tellLost(mirror);
      return;
    }
    let reply: HostResult<"transact">;
    try {
      reply = await call("transact", edit);
    } catch (error) {
      if ((error as { code?: string }).code !== "stale-write") {
        mirror.refused();
        // The view shows the document without the edit. An edit that the host wrote but could not commit is in it.
        try {
          install(await call("state"));
        } finally {
          catchUp();
        }
        throw error;
      }
      mirror.returned();
      catchUp();
      // The change that came first arrives before the refusal, or else with the whole document.
      if (mirror.latest === edit.baseVersion) install(await call("state"));
      continue;
    }
    mirror.accepted(reply);
    catchUp();
    return;
  }
}
function installPatch(patch: DocumentPatch): void {
  if (!ui || !sync.document) {
    readState();
    return;
  }
  receiveImages(patch.images);
  sync.document.receive(patch);
  if (patch.restores) sync.restored = patch.version;
  catchUp();
}

/** What the person has finished reaches the host, including edits queued while an earlier one settled. */
async function settle(): Promise<void> {
  for (let current = sync.chain; ; current = sync.chain) {
    await current;
    if (sync.chain === current) return;
  }
}

/** The handler of each request of the extension host, by its method. */
const viewHandlers: { [M in ViewMethod]: (args: ViewArgs<M>) => Promise<ViewResult<M>> } = {
  prepare_custom: async (state) => {
    receiveImages(state.images);
    if (!ui) throw new Error("The slide editor is not ready.");
    const prepared = await ui.canvas.output.drawStaticImages(state.deck, receivedImages, new Set(state.ids));
    const existing = new Set(state.deck.assets.map((asset) => asset.id));
    return {
      version: state.version,
      deck: prepared.deck,
      diagnostics: prepared.diagnostics,
      images: Object.fromEntries(
        prepared.deck.assets.filter((asset) => !existing.has(asset.id)).map((asset) => [asset.id, prepared.images[asset.id]!]),
      ),
    };
  },
  decode_image: async ({ assetId, images }) => {
    receiveImages(images);
    try {
      const image = await prepareImage(new File([receivedImages[assetId]! as Uint8Array<ArrayBuffer>], assetId), document);
      return { ...imageMetadata(image), ...(image.vector ? { vector: imageMetadata(image.vector), png: image.bytes } : {}) };
    } catch (error) {
      delete receivedImages[assetId];
      throw error;
    }
  },
  list_fonts: async ({ families }) => ({ fonts: await getFontChoices(document, families) }),
  settle: async () => {
    await settle();
    return true;
  },
  flush: async ({ agent }) => {
    if (!(await (agent && ui ? ui.agentWaitsForPerson({ settle }) : whenPersonIdle({ busy: personBusy, settle }))))
      throw viewError("editor-busy", "The user is composing text or dragging in the editor. Wait a moment and retry.");
    return true;
  },
  idle: async () => {
    const chain = sync.chain;
    await chain;
    return ui !== undefined && !personBusy() && sync.chain === chain;
  },
  inspect_slide: async ({ state, slideId }) => {
    receiveImages(state.images);
    return { version: state.version, ...(await inspectView(sdk, state.deck, slideId)) };
  },
  render_slide: async ({ state, slideId, width }) => {
    receiveImages(state.images);
    await document.fonts.ready;
    const key = JSON.stringify([state.deck, slideId, width, innerWidth, innerHeight, devicePixelRatio]);
    const data = await pngCache.get(key, async () =>
      base64(await renderView(sdk, state.deck, slideId, width, { resolveAssetUrl: assetUrl })),
    );
    return { version: state.version, mimeType: "image/png", data };
  },
  layout: async ({ deck, command }) => {
    try {
      return await layoutView(deck, command, extensions);
    } catch (error) {
      // The extension tells the agent that the edit was refused, as for an invalid operation.
      throw viewError("invalid-layout", error instanceof Error ? error.message : String(error));
    }
  },
  measure: (write) => measureView(write),
  prepare_imported_tables: (deck) => prepareImportedTables(deck, { document }),
};
function handle(request: ViewCall): Promise<unknown> {
  // TypeScript does not relate the arguments in the union of requests to the handler of their method.
  const handler = viewHandlers[request.method] as (args: unknown) => Promise<unknown>;
  return handler(request.args);
}
/** Tells of what the host could not do, with another try where the view can ask for one. */
function hostFailed({ operation, message, code = "" }: Extract<HostEvent, { kind: "failure" }>): void {
  const { what, next, advice, again } = HOST_FAILURES[operation];
  showFailure(what, new OperationError(code, message), {
    actions: again ? [{ label: "もう一度", run: () => void tryAgain(operation, again) }] : [],
    ...((next || advice) && { advice: next ? { [code]: next } : advice! }),
  });
}
async function tryAgain(operation: FailedOperation, method: "save" | "exportPptx" | "exportOther"): Promise<void> {
  try {
    const made = await afterEdits<boolean | ExportedFile | null>(() => call(method));
    if (made && typeof made === "object") ui?.showExport(made);
  } catch (error) {
    const { error: message = "", code } = replyError(error);
    hostFailed({ kind: "failure", operation, message, ...(code !== undefined && { code }) });
  }
}
window.addEventListener("message", (event) => {
  let message: ReturnType<typeof viewReceives>;
  try {
    message = viewReceives(event.data);
  } catch (error) {
    showFailure("文書の更新を受け取れませんでした", error, { advice: { "": "文書を開き直してください。" } });
    return;
  }
  if (!message) return;
  if (message.kind === "changes") {
    for (const listener of [...changes.listeners]) listener(message);
  } else if (message.kind === "agent_connection") {
    for (const listener of [...connection.listeners]) listener();
  } else if (message.kind === "file_state") {
    ui?.setFileState(message);
  } else if (message.kind === "save_refused") {
    ui?.saveRefused();
  } else if (message.kind === "reopened") {
    void load();
  } else if (message.kind === "file_read") {
    ui?.notify({ text: "ファイルの変更を読み込みました" });
  } else if (message.kind === "failure") {
    hostFailed(message);
  } else if (message.kind === "exported") {
    ui?.showExport(message.made);
  } else if (message.kind === "toggle_key_list") {
    ui?.toggleKeyList();
  } else if (message.kind === "release_image") delete receivedImages[message.id];
  else if (message.kind === "reply") {
    const p = calls.pending.get(message.id);
    calls.pending.delete(message.id);
    if (message.error !== undefined) p?.reject(Object.assign(new Error(message.error), { code: message.code }));
    else p?.resolve(message.value);
  } else if (message.kind === "state") install(message.state);
  else if (message.kind === "patch") installPatch(message.patch);
  else if (message.kind === "request") {
    const { id } = message;
    void Promise.resolve()
      .then(() => handle(viewCall(message)))
      .then(
        (value) => post({ kind: "reply", id, value }),
        (error) => post({ kind: "reply", id, ...replyError(error) }),
      );
  }
});
/** Tells VS Code whether the keys are for the document. A view that shows none has no use for them. */
function tellFocus(): void {
  if (ui) void call("focus", { focused: document.hasFocus() }).catch(() => {});
}
for (const type of ["focus", "blur"]) window.addEventListener(type, tellFocus);
/** Gives the keyboard to the slide, or to the text that is being edited, when no control has it. */
function focusSlide(): void {
  if (!ui || root.inert || document.activeElement !== document.body) return;
  ui.canvas.focus();
}
async function load({ first = false } = {}): Promise<void> {
  try {
    install(await call("state"));
    if (chosen === "git") ui?.notify({ text: "Git の前の版を開きました。保存すると、ファイルがこの内容に置き換わります。" });
    chosen = undefined;
    const inTab = await call("ready");
    // VS Code focuses a tab that the person opens, but the start of the page can take the focus away again.
    if (first && inTab) window.focus();
    tellFocus();
    focusSlide();
  } catch (error) {
    showUnopened(error);
  }
}
void load({ first: true });

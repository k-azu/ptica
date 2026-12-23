import { createDocumentEditor, getFontChoices, SlideCanvas, whenPersonIdle } from "@ptica/canvas";
import { Editor as BasicEditor, type Deck as StoredDeck } from "@ptica/core";
import { type EditorChangeEvent, type EditorChangeSource, StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import type { Editor, EditorOptions, ImageAsset, Operation } from "@ptica/extension-office/model";
import { MirroredDocument, type ViewUpdate } from "@ptica/host-tools";
import { prepareImportedTables } from "@ptica/renderer/adapter";
import { base64 } from "./base64.ts";
import { mountCanvasToolbar } from "./canvas-toolbar.ts";
import { vscodeEditorUi } from "./editor-ui.ts";
import { imageMetadata, prepareImage } from "./mcp-image.ts";
import { inspectView, layoutView, measureView, renderView } from "./mcp-view.ts";

import {
  type DocumentPatch,
  type HostArgs,
  type HostCall,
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

declare function acquireVsCodeApi(): { postMessage(message: unknown): void };
const vscode = acquireVsCodeApi();
const editorUi = vscodeEditorUi();
const { sdk } = editorUi;
const extensions = sdk.extensions;
/** Makes the Editor with the SDK's configuration, also for the bare canvas and for documents that do not go through StandardEditor. */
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
let ui: SlideCanvas | undefined, standardUi: StandardEditor | undefined;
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
  /** The person was told that an edit was left out, and has made no other edit since. */
  lost: boolean;
} = { document: undefined, chain: Promise.resolve(), snapshot: undefined, receivePatch: undefined, newImages: false, lost: false };
/**
 * The person composes text or drags. What the host sends waits for that to end, since showing it would cut the input
 * short, and so do the writes and the saves that ask with flush.
 */
const personBusy = () => (standardUi ?? ui)?.personBusy ?? false;
/** The width in CSS pixels at which the canvas shows a slide at 100%. */
const SLIDE_WIDTH = 960;
/** Each attempt asks the host again, so this many mean that the view and the host do not agree on the version. */
const COMPARE_ATTEMPTS = 20;
/** The changes that agents made, which the extension host keeps. */
const changes: EditorChangeSource & { readonly listeners: Set<(event: EditorChangeEvent) => void> } = {
  listeners: new Set(),
  subscribe: (listener) => {
    changes.listeners.add(listener);
    return () => changes.listeners.delete(listener);
  },
  list: () => call("changes"),
  compare: async (id) => {
    for (let attempt = 0; attempt < COMPARE_ATTEMPTS; attempt++) {
      await sync.chain;
      const comparison = await call("compareChange", { id });
      if (!comparison || !sync.document) return undefined;
      // The changes of the document arrive before the reply that was made after them. One that came since makes the reply old.
      if (comparison.version === sync.document.latest) return { ...comparison, deck: sync.document.host };
      if (sync.document.behind) install(await call("state"));
    }
    throw new Error("The document kept changing while the change was compared.");
  },
  // What the person did before they took the change back reaches the host first, and stays a step of its own.
  takeBack: (id, keys) => {
    sync.document?.endRun();
    const run = sync.chain.then(() => call("revertChange", keys ? { id, keys: [...keys] } : { id }));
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
  const data = receivedImages[asset.id] ?? ui?.images.bytes(asset.id);
  if (!data) throw new Error(`Image data is missing: ${asset.id}`);
  let encoded = encodedImages.get(data);
  if (encoded === undefined) {
    encoded = base64(data);
    encodedImages.set(data, encoded);
  }
  return `data:${asset.mimeType};base64,${encoded}`;
}
const root = document.getElementById("app")!;
root.addEventListener("keydown", (event) => {
  const { key, target } = event;
  if (!ui || !(target instanceof Element)) return;
  const { state } = ui;
  if (
    (key === "ArrowUp" || key === "ArrowDown") &&
    !event.defaultPrevented &&
    !event.ctrlKey &&
    !event.metaKey &&
    !event.altKey &&
    !event.shiftKey &&
    !event.isComposing &&
    !state.selection.length &&
    state.mode.kind !== "text" &&
    state.mode.kind !== "draw" &&
    state.gesture === null &&
    target.matches(".pg-canvas") &&
    ui.view.layout.surface.contains(target)
  ) {
    event.preventDefault();
    event.stopPropagation();
    ui.selectSlide(state.slideIndex + (key === "ArrowUp" ? -1 : 1));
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
/**
 * Shows an error at the foot of the view: only its text, until the close button or the next action that succeeds.
 * With the standard editor its red notice shows it. The bare canvas has none, so the page's box shows it.
 */
function showError(error: unknown): void {
  const message = error instanceof Error ? error.message : String(error);
  if (standardUi) {
    standardUi.notify({ kind: "error", text: message });
    return;
  }
  const box = document.getElementById("error")!;
  const text = document.createElement("span");
  text.textContent = message;
  const close = document.createElement("button");
  close.type = "button";
  close.textContent = "閉じる";
  close.onclick = clearError;
  box.replaceChildren(text, close);
}
function clearError(): void {
  // Only an error goes. Another notice stays for its time, even when the document arrives again.
  if (standardUi) {
    if (standardUi.notice?.kind === "error") standardUi.dismissNotice();
  } else document.getElementById("error")!.replaceChildren();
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
  const update = mirror.catchUp(ui.editor.deck);
  if (update) show(mirror, update);
  const state = sync.snapshot;
  sync.snapshot = undefined;
  if (state) installRest(state);
  tellLost(mirror);
  if (mirror.behind) void call("state").then(install).catch(showError);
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
  ui!.setDocument(documentEditor(deck as StoredDeck), receivedImages, { preserveView: true });
  mirror.opened(ui!.editor.deck);
}
/** An edit that no longer fits the document after another change, such as one of a deleted shape, is left out. The person hears of it once. */
function tellLost(mirror: MirroredDocument): void {
  if (!mirror.takeLost()) return;
  sync.lost = true;
  showError("ほかの変更と重なったため、反映できなかった編集があります。");
}
function install(state: Snapshot): void {
  extensions.assertCapabilities(state.extensions);
  receiveImages(state.images);
  // As the document arrives. The view can show it much later, and an error since then must stay.
  if (!sync.lost) clearError();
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
/** Creates the editor of the view with the first document. */
function open(state: Snapshot): void {
  const options: StandardEditorOptions = {
    ...editorUi,
    deck: state.deck,
    images: receivedImages,
    width: SLIDE_WIDTH,
    title: state.title,
    fitToViewport: true,
    createEditor,
    files: {
      loadDocumentSource: async () => (await call("loadDocumentSource")) ?? undefined,
      newDocument: () => {
        void sync.chain.then(() => call("newDocument")).catch(showError);
      },
      importPptx: () => {
        void call("importPptx").catch(showError);
      },
      download: (data, name) => {
        void sync.chain.then(() => call("download", { data, name })).catch(showError);
      },
      rename: async (name) => {
        if (ui?.state.busy) throw new Error("IME変換を確定してから名前を変更してください");
        root.inert = true;
        try {
          await sync.chain;
          return await call("rename", { name });
        } finally {
          root.inert = false;
        }
      },
      save: () => sync.chain.then(() => call("save")),
      open: () => {
        void call("open").catch(showError);
      },
      exportPptx: () => {
        void sync.chain.then(() => call("exportPptx")).catch(showError);
      },
    },
  };
  if (document.body.dataset.layout === "canvas")
    ui = new SlideCanvas(root, {
      ...sdk.canvasOptions(),
      ...options,
      drawStaticImagesAhead: true,
      editor: documentEditor(state.deck),
      images: receivedImages,
    });
  else {
    standardUi = new StandardEditor(root, options);
    standardUi.followChanges(changes);
    ui = standardUi.canvas;
  }
  if (!standardUi)
    mountCanvasToolbar(root, ui, () => {
      void sync.chain.then(() => call("save")).catch(showError);
    });
  sync.document = new MirroredDocument(state.version, ui.editor.deck);
  sync.newImages = false;
}
/** Shows what a snapshot holds besides the document, once the view shows the document. */
function installRest(state: Snapshot): void {
  standardUi?.setFileState({ title: state.title, dirty: state.dirty });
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
        .catch(showError);
      return null;
    }
    override redo(): null {
      sync.document?.endRun();
      sync.chain = sync.chain
        .then(async () => {
          await call("redo");
        })
        .catch(showError);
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
      if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
    } finally {
      receiving = false;
    }
  };
  editor.subscribe((event) => {
    if (receiving || !sync.document) return;
    const images: Record<string, Uint8Array> = {};
    for (const op of event.operations)
      if (op.type === "insertAsset") {
        const data = ui?.images.bytes(op.asset.id);
        if (data) {
          images[op.asset.id] = data;
          // StandardEditor clones receivedImages into its own ImageStore; keep local inserts here so setDocument preserves them.
          receivedImages[op.asset.id] = data;
        }
      }
    sync.lost = false;
    // Changes with the same mergeKey, such as typing in one text, make one step of undo in the host. The host merges the
    // calls that it gets, and changes that wait for the same call go in it.
    if (sync.document.edited(event.operations, { mergeKey: event.mergeKey, images }))
      sync.chain = sync.chain.then(sendEdit).catch(showError);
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
    void call("state").then(install).catch(showError);
    return;
  }
  receiveImages(patch.images);
  sync.document.receive(patch);
  catchUp();
}

/** The handler of each request of the extension host, by its method. */
const viewHandlers: { [M in ViewMethod]: (args: ViewArgs<M>) => Promise<ViewResult<M>> } = {
  prepare_custom: async (state) => {
    receiveImages(state.images);
    if (!ui) throw new Error("The slide editor is not ready.");
    const prepared = await ui.output.drawStaticImages(state.deck, receivedImages, new Set(state.ids));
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
  flush: async () => {
    // What the person has finished goes to the host first, including edits queued while an earlier one settled.
    const settle = async () => {
      for (let current = sync.chain; ; current = sync.chain) {
        await current;
        if (sync.chain === current) return;
      }
    };
    if (!(await whenPersonIdle({ busy: personBusy, settle })))
      throw viewError("editor-busy", "The user is composing text or dragging in the editor. Wait a moment and retry.");
    return true;
  },
  auto_save_ready: async () => {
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
window.addEventListener("message", (event) => {
  let message: ReturnType<typeof viewReceives>;
  try {
    message = viewReceives(event.data);
  } catch (error) {
    showError(error);
    return;
  }
  if (!message) return;
  if (message.kind === "changes") {
    for (const listener of [...changes.listeners]) listener(message);
  } else if (message.kind === "file_state") {
    standardUi?.setFileState(message);
  } else if (message.kind === "focus_canvas") {
    // When the tab is chosen and no control has the focus, the canvas takes the keyboard.
    if (!root.inert && document.activeElement === document.body && ui?.state.mode.kind !== "text") ui?.focus();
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
void call("state")
  .then(async (state) => {
    install(state);
    await call("ready");
  })
  .catch(showError);

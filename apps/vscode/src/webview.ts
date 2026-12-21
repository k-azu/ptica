import { createDocumentEditor, getFontChoices, SlideCanvas } from "@ptica/canvas";
import { Editor as BasicEditor, type Deck as StoredDeck } from "@ptica/core";
import { StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import type { Deck, Editor, EditorOptions, ImageAsset, Operation } from "@ptica/extension-office/model";
import type { ProposalPreview } from "@ptica/host-tools";
import { renderSlide, type SlideView } from "@ptica/renderer";
import { prepareImportedTables } from "@ptica/renderer/adapter";
import { base64 } from "./base64.ts";
import { mountCanvasToolbar } from "./canvas-toolbar.ts";
import { vscodeEditorUi } from "./editor-ui.ts";
import { imageMetadata, prepareImage } from "./mcp-image.ts";
import { inspectView, layoutView, measureView, renderView } from "./mcp-view.ts";
import { showsArrival } from "./proposal-arrival.ts";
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
import {
  CHANGED_CLASS,
  ReviewFocus,
  type ReviewFocusState,
  type ReviewFocusView,
  type ReviewSide,
  SIDE_LABELS,
  type Size,
  scaleSlide,
} from "./review-focus.ts";

declare function acquireVsCodeApi(): { postMessage(message: unknown): void };
const vscode = acquireVsCodeApi();
const editorUi = vscodeEditorUi();
const { sdk } = editorUi;
const extensions = sdk.extensions;
/** StandardEditor を通らない Canvas と文書の差し替えも、SDK の構成で Editor を作る。 */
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
  /** The version of the host's document that the view shows. */
  version: number;
  /** Counts the documents that the view has installed. An edit made on an earlier one is not sent. */
  generation: number;
  /** The edits of the view in their order, and the requests that must come after them. */
  chain: Promise<void>;
  /** A document from the host that waits for the composition of text to end. */
  queued: Snapshot | undefined;
  /** The edits of the view that the host has not taken yet. */
  localChanges: number;
  /** Applies operations from the host to the editor without sending them back. */
  receivePatch: ((operations: readonly Operation[]) => void) | undefined;
} = { version: 0, generation: 0, chain: Promise.resolve(), queued: undefined, localChanges: 0, receivePatch: undefined };
/**
 * What locks the editor of the view: a rename, or the accept of a proposal. The click comes before the host's first
 * message, and a command can start an accept outside the view, so the view keeps a mark for each. The table on
 * `createHostDeckTools` relates them to the other marks of an accept.
 */
const lock: { renaming: boolean; localAccept: string | null; hostAccept: string | null } = {
  renaming: false,
  localAccept: null,
  hostAccept: null,
};
/** The proposal being accepted, by this view or another way. */
const accepting = () => lock.localAccept ?? lock.hostAccept;
/** The width in CSS pixels at which the canvas and the review show a slide at 100%. */
const SLIDE_WIDTH = 960;
const review: {
  /** The proposal in review, or the one that waits for the document to catch up before the review shows it. */
  id: string | undefined;
  /** The open review, which keeps its state across redraws of the same proposal and releases what it drew. */
  open: ReviewView | undefined;
  /** Whether the review outlines the changed elements. The choice lasts while the view is open. */
  outlines: boolean;
  /** The slides that the review drew, by their elements. Closing the review or drawing it again releases them. */
  slides: Map<HTMLElement, SlideView>;
} = { id: undefined, open: undefined, outlines: true, slides: new Map() };
/** Release the slide with this element that the review drew, or every one of them. */
function releaseReviewSlides(element?: HTMLElement): void {
  for (const key of element ? [element] : [...review.slides.keys()]) {
    review.slides.get(key)?.dispose();
    review.slides.delete(key);
  }
}
interface ReviewView {
  updateButtons(): void;
  /** The scroll position of the list, and the slide shown large, if any. */
  keep(): { listScroll: number; focus: ReviewFocusState | undefined };
  /** Handles a key of the review. Returns whether the key was used. */
  keydown(event: KeyboardEvent): boolean;
  dispose(): void;
}
/** The proposals that wait for the person to accept or discard them. */
const inbox: {
  proposals: { id: string; label: string }[];
  /**
   * Proposals that this view asked to review: one chosen in the list, or the one in review again on a newer version.
   * The extension sends those and the agent's new proposals in the same message.
   */
  requested: Set<string>;
  /** Proposals that arrived while the person was working and that they have not reviewed yet. */
  unseen: Set<string>;
  /** Proposals that this view asked to discard, until the host replies. */
  rejecting: Set<string>;
} = { proposals: [], requested: new Set(), unseen: new Set(), rejecting: new Set() };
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
    ui.previewId === null &&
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
    // VS Codeへのキー転送を止め、Chromiumの「書式なしで貼り付け」を編集領域に届ける。
    event.stopPropagation();
  }
});
// The review replaces the editor in the view, so its keys work wherever the focus is. VS Code does not receive them.
document.addEventListener("keydown", (event) => {
  if (accepting() && (event.key === "Escape" || ((event.ctrlKey || event.metaKey) && /^[zy]$/i.test(event.key)))) {
    event.preventDefault();
    event.stopPropagation();
    return;
  }
  if (!review.open || event.defaultPrevented || !review.open.keydown(event)) return;
  event.preventDefault();
  event.stopPropagation();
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
/** 誤りを画面の下に出す。文言だけを示し、閉じるボタンか次の操作の成功で消す。 */
function showError(error: unknown): void {
  const box = document.getElementById("error")!;
  const message = document.createElement("span");
  message.textContent = error instanceof Error ? error.message : String(error);
  const close = document.createElement("button");
  close.type = "button";
  close.textContent = "閉じる";
  close.onclick = clearError;
  box.replaceChildren(message, close);
}
function clearError(): void {
  document.getElementById("error")!.replaceChildren();
}
function receiveImages(images: Record<string, Uint8Array>): void {
  if (!Object.keys(images).length) return;
  Object.assign(receivedImages, images);
  invalidatePng();
}
/** Waits for the composition of text to end while a document from the host is queued, so that an idle view does no work. */
let queuedTimer: ReturnType<typeof setInterval> | undefined;
/** Installs the queued document once the composition ends, without interrupting the composition. */
function installQueued(): void {
  if (ui?.state.busy) return;
  clearInterval(queuedTimer);
  queuedTimer = undefined;
  const state = sync.queued;
  sync.queued = undefined;
  if (state) install(state);
}
function install(state: Snapshot): void {
  if (state.version < sync.version) return;
  extensions.assertCapabilities(state.extensions);
  receiveImages(state.images);
  if (ui?.state.busy) {
    sync.queued = state;
    queuedTimer ??= setInterval(installQueued, 30);
    return;
  }
  inbox.proposals = state.proposals;
  sync.generation++;
  sync.version = state.version;
  if (ui) {
    ui.setDocument(documentEditor(state.deck), receivedImages, { preserveView: true });
  } else {
    // Only initialize from the snapshot. A queued snapshot may outlive the unlock message.
    lock.hostAccept = state.accepting;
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
          lock.renaming = true;
          root.inert = true;
          try {
            await sync.chain;
            return await call("rename", { name });
          } finally {
            lock.renaming = false;
            updateAcceptance();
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
      ui = standardUi.canvas;
    }
    if (!standardUi)
      mountCanvasToolbar(root, ui, () => {
        void sync.chain.then(() => call("save")).catch(showError);
      });
  }
  updateAcceptance();
  standardUi?.setFileState({ title: state.title, dirty: state.dirty });
  if (standardUi && !standardUi.aside.querySelector(".pg-ai-welcome")) {
    const card = document.createElement("section");
    card.className = "pg-ai-welcome";
    const label = document.createElement("span");
    label.className = "pg-eyebrow";
    label.textContent = "AI アシスタント";
    const heading = document.createElement("h2");
    heading.textContent = "アイデアを、スライドに。";
    const description = document.createElement("p");
    description.textContent = "VSCodeのCodexやClaude Codeから作成・修正を依頼できます。届いた提案は、反映する前に確認できます。";
    const example = document.createElement("blockquote");
    example.textContent = "「このスライドを、図と表でわかりやすく整理して」";
    card.append(label, heading, description, example);
    standardUi.aside.append(card);
  }
  renderProposalList();
  // 確認中の提案は最新の文書へ載せ直して表示し直す。反映・破棄済みなら確認画面を閉じる。
  if (review.id && inbox.proposals.some((p) => p.id === review.id)) requestReview(review.id);
  else if (review.id) closeReview();
  clearError();
}
function closeReview(): void {
  review.open?.dispose();
  review.open = undefined;
  releaseReviewSlides();
  document.getElementById("proposal")?.remove();
  review.id = undefined;
  root.hidden = false;
}
function requestReview(id: string): void {
  inbox.requested.add(id);
  inbox.unseen.delete(id);
  void call("showProposal", { id }).catch((error) => {
    inbox.requested.delete(id);
    showError(error);
  });
}
function updateAcceptance(): void {
  const id = accepting();
  root.inert = lock.renaming || id !== null;
  review.open?.updateButtons();
}
function decide(method: "accept" | "reject", id: string, reviewedVersion?: number): void {
  if (accepting() || inbox.rejecting.has(id)) return;
  if (method === "accept") lock.localAccept = id;
  else inbox.rejecting.add(id);
  updateAcceptance();
  renderProposalList();
  void sync.chain
    .then(() => call(method, { id, ...(reviewedVersion === undefined ? {} : { reviewedVersion }) }))
    .then(clearError, showError)
    .finally(() => {
      if (method === "accept") lock.localAccept = null;
      else inbox.rejecting.delete(id);
      updateAcceptance();
      renderProposalList();
    });
}
/** AIタブに未承認の提案を並べ、確認画面を閉じた後も反映・破棄できるようにする。 */
function renderProposalList(): void {
  if (!standardUi) return;
  standardUi.aside.querySelector(".pg-ai-proposals")?.remove();
  standardUi.aside.querySelector(".pg-ai-welcome")?.toggleAttribute("hidden", inbox.proposals.length > 0);
  for (const id of inbox.unseen) if (!inbox.proposals.some((p) => p.id === id)) inbox.unseen.delete(id);
  if (!inbox.proposals.length) return;
  const section = document.createElement("section");
  section.className = "pg-ai-proposals";
  const heading = document.createElement("h3");
  heading.textContent = `未承認の提案（${inbox.proposals.length}件）`;
  section.append(heading);
  if (inbox.unseen.size) {
    const notice = document.createElement("p");
    notice.className = "pg-ai-notice";
    notice.setAttribute("role", "status");
    notice.textContent = `新しい提案が ${inbox.unseen.size} 件届きました。「確認」で内容を見られます`;
    section.append(notice);
  }
  const list = document.createElement("ul");
  for (const proposal of inbox.proposals) {
    const item = document.createElement("li");
    item.toggleAttribute("data-new", inbox.unseen.has(proposal.id));
    const label = document.createElement("span");
    label.textContent = proposal.label;
    const show = document.createElement("button");
    show.textContent = "確認";
    show.className = "pg-primary";
    show.onclick = () => requestReview(proposal.id);
    const reject = document.createElement("button");
    reject.disabled = inbox.rejecting.has(proposal.id);
    reject.textContent = reject.disabled ? "破棄中…" : "破棄";
    reject.dataset.proposal = proposal.id;
    reject.onclick = () => decide("reject", proposal.id);
    item.append(label, show, reject);
    list.append(item);
  }
  section.append(list);
  standardUi.aside.prepend(section);
}
function createEditor(deck: StoredDeck, options: EditorOptions): Editor {
  let receiving = false;
  type Batch = { operations: Operation[]; images: Record<string, Uint8Array>; count: number; mergeKey: string | undefined };
  let waiting: Batch | undefined;
  class MirrorEditor extends BasicEditor {
    override undo(): null {
      waiting = undefined;
      sync.chain = sync.chain
        .then(async () => {
          await call("undo");
        })
        .catch(showError);
      return null;
    }
    override redo(): null {
      waiting = undefined;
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
    if (receiving) return;
    sync.localChanges++;
    const ownGeneration = sync.generation;
    const images: Record<string, Uint8Array> = {};
    for (const op of event.operations)
      if (op.type === "insertAsset") {
        const data = ui?.images.bytes(op.asset.id);
        if (data) images[op.asset.id] = data;
      }
    // Changes with the same mergeKey, such as typing in one text, make one step of undo in the host. The host merges the
    // calls that it gets, and changes that wait for the same call go in it.
    const mergeKey = event.mergeKey;
    if (mergeKey && waiting?.mergeKey === mergeKey) {
      waiting.operations.push(...event.operations);
      Object.assign(waiting.images, images);
      waiting.count++;
      return;
    }
    const batch: Batch = { operations: [...event.operations], images, count: 1, mergeKey };
    waiting = mergeKey ? batch : undefined;
    sync.chain = sync.chain
      .then(async () => {
        if (waiting === batch) waiting = undefined;
        if (sync.generation !== ownGeneration) return;
        try {
          const state = await call("transact", {
            baseVersion: sync.version,
            operations: batch.operations,
            images: batch.images,
            ...(batch.mergeKey ? { mergeKey: batch.mergeKey } : {}),
          });
          sync.version = state.version;
        } catch (error) {
          install(await call("state"));
          showError(error);
        }
      })
      .catch(showError)
      .finally(() => {
        sync.localChanges -= batch.count;
      });
  });
  return editor;
}
function installPatch(patch: DocumentPatch): void {
  if (patch.version <= sync.version) return;
  receiveImages(patch.images);
  if (
    !ui ||
    ui.state.busy ||
    sync.queued ||
    root.hidden ||
    Object.keys(patch.images).length ||
    sync.localChanges ||
    sync.version !== patch.baseVersion
  ) {
    void call("state").then(install).catch(showError);
    return;
  }
  try {
    sync.receivePatch?.(patch.operations);
    sync.version = patch.version;
  } catch (error) {
    void call("state").then(install).catch(showError);
    showError(error);
  }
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
    await sync.chain;
    if (ui?.state.busy)
      throw viewError("editor-composing", "The editor is composing text with an input method. Finish the composition, then retry.");
    return true;
  },
  auto_save_ready: async () => {
    await sync.chain;
    return Boolean(ui && !ui.state.busy);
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
  measure: (proposal) => measureView(proposal),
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
  if (message.kind === "accepting") {
    lock.hostAccept = message.id;
    updateAcceptance();
  } else if (message.kind === "file_state") {
    standardUi?.setFileState(message);
  } else if (message.kind === "focus_canvas") {
    // タブを選んだときにフォーカスする操作欄がなければ、キャンバスをキーボードの入口にする。
    if (!root.hidden && !root.inert && document.activeElement === document.body && ui?.state.mode.kind !== "text") ui?.focus();
  } else if (message.kind === "release_image") delete receivedImages[message.id];
  else if (message.kind === "reply") {
    const p = calls.pending.get(message.id);
    calls.pending.delete(message.id);
    if (message.error !== undefined) p?.reject(new Error(message.error));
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
  } else if (message.kind === "proposal" && ui) {
    receiveImages(message.images);
    // A revision takes the place of the proposal it revises, in the review and in the list.
    const revises = message.replaces;
    const asked =
      inbox.requested.delete(message.id) ||
      review.id === message.id ||
      (revises !== undefined && (inbox.requested.delete(revises) || review.id === revises));
    if (revises !== undefined) {
      inbox.proposals = inbox.proposals.filter((p) => p.id !== revises);
      inbox.unseen.delete(revises);
    }
    const canvas = ui;
    if (
      !showsArrival({
        id: message.id,
        revises,
        asked,
        reviewing: review.id,
        reviewOpen: review.open !== undefined,
        accepting: accepting() !== null,
        canShow: (trigger) => canvas.canShowProposal({ trigger }),
      })
    ) {
      if (!review.open && review.id !== undefined && (review.id === message.id || review.id === revises)) review.id = undefined;
      // A new proposal from the agent does not take over the view while the person works. It waits in the list.
      if (!inbox.proposals.some((p) => p.id === message.id))
        inbox.proposals = [...inbox.proposals, { id: message.id, label: message.label }];
      inbox.unseen.add(message.id);
      renderProposalList();
      return;
    }
    if (message.version !== sync.version) {
      // 画面の文書が追いつくまで待つ。install後に載せ直した提案を取り直す。
      review.id = message.id;
      return;
    }
    if (!inbox.proposals.some((p) => p.id === message.id)) inbox.proposals = [...inbox.proposals, { id: message.id, label: message.label }];
    renderProposalList();
    showReview(message.id, message.label, message.proposal);
  }
});
/** Shows or hides the outlines around the changed elements in the review. */
function setOutlines(shown: boolean): void {
  review.outlines = shown;
  const panel = document.getElementById("proposal");
  if (!panel) return;
  panel.dataset.outlines = shown ? "shown" : "hidden";
  panel.querySelector(".pg-review-outlines")?.setAttribute("aria-pressed", String(shown));
}
/**
 * Shows each slide that a proposal changes, added and removed ones included, before and after the change, with
 * outlines around the changed elements. Selecting a slide shows it large in the focus view.
 */
function showReview(id: string, label: string, proposal: ProposalPreview): void {
  if (!ui) return;
  const previous = document.getElementById("proposal");
  // Drawing the same proposal again after a document update keeps the scroll position and the slide shown large.
  const kept = previous?.dataset.id === id ? review.open?.keep() : undefined;
  const hadFocus = !!previous?.contains(document.activeElement);
  review.open?.dispose();
  review.open = undefined;
  releaseReviewSlides();
  previous?.remove();
  review.id = id;
  inbox.unseen.delete(id);
  const panel = document.createElement("section");
  panel.id = "proposal";
  panel.dataset.id = id;
  panel.dataset.outlines = review.outlines ? "shown" : "hidden";
  panel.className = "pg-review";
  panel.setAttribute("role", "dialog");
  panel.setAttribute("aria-label", "AIの提案を確認");
  panel.setAttribute("aria-modal", "true");
  document.body.append(panel);
  const heading = document.createElement("h2");
  heading.textContent = label;
  const reviewHeader = document.createElement("header");
  reviewHeader.className = "pg-review-header";
  reviewHeader.append(heading);
  panel.append(reviewHeader);
  // The canvas and the proposals hold the stored form, with the Office types and the drawing types of the core.
  const before = ui.editor.deck as StoredDeck,
    after = proposal.preview as StoredDeck | null;
  const beforeIds = new Set(before.slides.map((s) => s.id)),
    afterIds = new Set(after?.slides.map((s) => s.id) ?? []);
  const changed = new Set(proposal.changes.slides);
  for (const s of before.slides) if (!afterIds.has(s.id)) changed.add(s.id);
  for (const s of after?.slides ?? []) if (!beforeIds.has(s.id)) changed.add(s.id);
  let targets = [...(after?.slides ?? []).map((s) => s.id), ...before.slides.filter((s) => !afterIds.has(s.id)).map((s) => s.id)].filter(
    (s) => changed.has(s),
  );
  if (!targets.length && after && proposal.changes.scope !== "slides") targets = after.slides.map((s) => s.id);
  const added = targets.filter((s) => !beforeIds.has(s)).length,
    removed = targets.filter((s) => !afterIds.has(s)).length;
  const detail = document.createElement("p");
  detail.textContent = after
    ? proposal.changes.scope === "order"
      ? "スライドの順序が変わります。"
      : `${targets.length}枚のスライドに変更があります${added || removed ? `（追加${added}枚・削除${removed}枚）` : ""}。枠で囲んだ要素が変わります。`
    : "文書の更新と競合しています。AIに読み直しを依頼するか、提案を破棄してください。";
  reviewHeader.append(detail);
  const outlines = document.createElement("button");
  outlines.className = "pg-review-outlines";
  outlines.textContent = "変更箇所の枠";
  outlines.title = "変更箇所の枠の表示を切り替え (H)";
  outlines.setAttribute("aria-pressed", String(review.outlines));
  outlines.onclick = () => setOutlines(!review.outlines);
  reviewHeader.append(outlines);
  const action = (run: () => void) => {
    const button = document.createElement("button");
    button.onclick = run;
    reviewHeader.append(button);
    return button;
  };
  const reviewedVersion = sync.version;
  const accept = action(() => decide("accept", id, reviewedVersion));
  accept.className = "pg-primary";
  accept.dataset.proposal = id;
  const reject = action(() => decide("reject", id));
  reject.dataset.proposal = id;
  const later = action(closeReview);
  later.textContent = "あとで確認";
  function updateButtons(): void {
    const busy = accepting() !== null || inbox.rejecting.has(id);
    panel.setAttribute("aria-busy", String(busy));
    accept.textContent = accepting() === id ? "反映中…" : "提案を反映";
    reject.textContent = inbox.rejecting.has(id) ? "破棄中…" : "提案を破棄";
    accept.disabled = busy || !after;
    reject.disabled = busy;
    later.disabled = busy;
  }
  updateButtons();
  const sides: ReviewSide[] = after ? ["before", "after"] : ["before"];
  // Each deck is resolved once for all of its slides.
  const views = new Map<StoredDeck, Deck>();
  const drawn = (deck: StoredDeck) => {
    const view = views.get(deck) ?? sdk.drawingDocument(deck);
    views.set(deck, view);
    return view;
  };
  /** Draws a side of a slide at 100% with outlines around the changed elements, or says why the side has no slide. */
  const draw = (slideId: string, side: ReviewSide): ReviewFocusView => {
    const deck = side === "before" ? before : after!;
    const size = { width: SLIDE_WIDTH, height: (SLIDE_WIDTH * deck.slideSize.cy) / deck.slideSize.cx };
    if (!deck.slides.some((s) => s.id === slideId)) return { content: side === "before" ? "（新しいスライド）" : "（削除されます）", size };
    const view = drawn(deck);
    const rendered = renderSlide(
      view,
      view.slides.find((s) => s.id === slideId)!,
      sdk.renderOptions({ document, width: SLIDE_WIDTH, resolveAssetUrl: assetUrl }),
    );
    review.slides.set(rendered.element, rendered);
    for (const elementId of proposal.changes.elements)
      for (const node of rendered.element.querySelectorAll(`[data-element-id="${CSS.escape(elementId)}"]`))
        node.classList.add(CHANGED_CLASS);
    return { content: rendered.element, size };
  };
  const slides = targets.map((slideId) => {
    const index = (after?.slides ?? before.slides).findIndex((s) => s.id === slideId);
    const caption = !beforeIds.has(slideId)
      ? `スライド ${index + 1}（追加）`
      : !afterIds.has(slideId)
        ? `スライド ${before.slides.findIndex((s) => s.id === slideId) + 1}（削除）`
        : `スライド ${index + 1}`;
    return { id: slideId, caption };
  });
  const frames: { frame: HTMLElement; slide: HTMLElement | null; size: Size }[] = [];
  // The two sides share the width of the view, and each stays within its height.
  const layoutList = () => {
    const { clientWidth, clientHeight } = document.documentElement;
    const width = Math.max(200, Math.min((clientWidth - 112) / 2, ((clientHeight - 160) * before.slideSize.cx) / before.slideSize.cy));
    for (const { frame, slide, size } of frames) scaleSlide(frame, slide, size, width / SLIDE_WIDTH);
  };
  let focus: ReviewFocus | undefined;
  let listScroll = 0;
  const openFocus = (state: ReviewFocusState) => {
    focus?.dispose();
    panel.dataset.mode = "focus";
    focus = new ReviewFocus(
      panel,
      {
        slides,
        sides: sides.map((side) => ({ key: side, label: SIDE_LABELS[side] })),
        render: (slideId, side) => draw(slideId, side === "before" ? "before" : "after"),
        release: releaseReviewSlides,
        close: closeFocus,
      },
      state,
    );
  };
  const closeFocus = () => {
    if (!focus) return;
    const { slideId, side } = focus.state;
    focus.dispose();
    focus = undefined;
    delete panel.dataset.mode;
    if (document.scrollingElement) document.scrollingElement.scrollTop = listScroll;
    // Return the keyboard to the slide that was shown large.
    panel.querySelector<HTMLElement>(`[data-review-slide="${CSS.escape(slideId)}"][data-review-side="${side}"]`)?.focus();
  };
  for (const slide of slides) {
    const row = document.createElement("div");
    row.className = "pg-review-row";
    const caption = document.createElement("h3");
    caption.textContent = slide.caption;
    const pair = document.createElement("div");
    pair.className = "pg-review-pair";
    for (const side of sides) {
      const figure = document.createElement("figure");
      const figcaption = document.createElement("figcaption");
      figcaption.textContent = SIDE_LABELS[side];
      const view = draw(slide.id, side);
      const frame = document.createElement("div");
      frame.dataset.reviewSlide = slide.id;
      frame.dataset.reviewSide = side;
      frame.tabIndex = 0;
      frame.setAttribute("role", "button");
      frame.setAttribute("aria-label", `${slide.caption}の${SIDE_LABELS[side]}を拡大表示`);
      frame.title = "クリックで拡大表示";
      let rendered: HTMLElement | null = null;
      if (typeof view.content === "string") {
        frame.className = "pg-review-empty";
        frame.textContent = view.content;
      } else {
        frame.className = "pg-review-slide";
        rendered = view.content;
        frame.append(rendered);
      }
      frames.push({ frame, slide: rendered, size: view.size });
      // A side without the slide opens the other side, which has it.
      const shown: ReviewSide = rendered || sides.length < 2 ? side : side === "before" ? "after" : "before";
      const open = () => {
        listScroll = document.scrollingElement?.scrollTop ?? 0;
        openFocus({ slideId: slide.id, side: shown, zoom: "fit", scrollLeft: 0, scrollTop: 0 });
        focus?.focus();
      };
      frame.onclick = open;
      frame.onkeydown = (event) => {
        if (event.key !== "Enter" && event.key !== " ") return;
        event.preventDefault();
        open();
      };
      figure.append(figcaption, frame);
      pair.append(figure);
    }
    row.append(caption, pair);
    panel.append(row);
  }
  window.addEventListener("resize", layoutList);
  review.open = {
    updateButtons,
    keep: () => ({ listScroll: focus ? listScroll : (document.scrollingElement?.scrollTop ?? 0), focus: focus?.state }),
    keydown: (event) => {
      if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return false;
      if ((event.key === "h" || event.key === "H") && !(event.target as Element | null)?.closest?.("input, textarea, select")) {
        setOutlines(!review.outlines);
        return true;
      }
      return focus?.keydown(event) ?? false;
    },
    dispose: () => {
      window.removeEventListener("resize", layoutList);
      focus?.dispose();
      focus = undefined;
    },
  };
  root.hidden = true;
  layoutList();
  const keptFocus = kept?.focus;
  if (keptFocus && slides.some((s) => s.id === keptFocus.slideId)) {
    listScroll = kept.listScroll;
    openFocus(keptFocus);
    if (hadFocus) focus?.focus();
  } else if (kept && document.scrollingElement) document.scrollingElement.scrollTop = kept.listScroll;
  else reviewHeader.querySelector<HTMLButtonElement>("button[data-proposal]:not(:disabled)")?.focus();
}
void call("state")
  .then(async (state) => {
    install(state);
    await call("ready");
  })
  .catch(showError);

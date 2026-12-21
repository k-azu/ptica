import { createDocumentEditor, getFontChoices, SlideCanvas } from "@ptica/canvas";
import { Editor as BasicEditor, type Deck as StoredDeck } from "@ptica/core";
import { type ReviewHandlers, type ReviewInput, type ReviewResult, StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import type { Editor, EditorOptions, ImageAsset, Operation } from "@ptica/extension-office/model";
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
/** The width in CSS pixels at which the canvas shows a slide at 100%. */
const SLIDE_WIDTH = 960;
/**
 * What the view reviews. The review screen belongs to the editor UI, which both reference apps share; the proposals
 * live in the extension host, which sends each one as the plain data of `reviewInput`.
 */
const review: {
  /** The proposal in review, or the one that waits for the document to catch up before the review shows it. */
  id: string | undefined;
  /** Whether the review says that the proposal cannot be applied. Such a review stays until the person closes it. */
  blocked: boolean;
} = { id: undefined, blocked: false };
/** The proposal the editor shows the review of, if any. */
const reviewing = (): string | undefined => standardUi?.reviewId;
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
/**
 * While a proposal is being applied, and while one is reviewed, the editing keys of VS Code must not reach it: the
 * review suspends editing so that the proposal the person is looking at keeps applying (U3), and an undo during an
 * accept would race with it. Other undos still reach the extension, and the review then says it cannot be applied.
 */
document.addEventListener("keydown", (event) => {
  const editing = (event.ctrlKey || event.metaKey) && /^[zy]$/i.test(event.key);
  if (!(accepting() ? event.key === "Escape" || editing : reviewing() !== undefined && editing)) return;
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
  // 確認中の提案は最新の文書の上で出し直す。反映・破棄済みなら確認画面を閉じるが、
  // すでに理由を示している確認画面は、利用者が閉じるまで残す（U6、B3）。
  if (review.id && inbox.proposals.some((p) => p.id === review.id)) requestReview(review.id);
  else if (review.id && !review.blocked) closeReview();
  clearError();
}
/**
 * Shows a proposal in the editor's review screen. A revision of the proposal under review swaps in place, keeping the
 * comment, the checks and the scroll position (R12); any other proposal starts a new review.
 */
function showReview(id: string, input: ReviewInput): void {
  // The review screen belongs to the standard editor. The canvas layout is a bare canvas for a host that builds the
  // rest of its UI itself, so a proposal waits there until the host decides, such as with the ptica.acceptProposal
  // command.
  if (!standardUi) return;
  review.id = id;
  review.blocked = input.blocked !== undefined;
  inbox.unseen.delete(id);
  const open = standardUi.reviewId;
  if (open !== undefined && (open === id || input.revisions.some((revision) => revision.id === open))) standardUi.updateReview(input);
  else standardUi.openReview(input, reviewHandlers, { resolveAssetUrl: assetUrl });
  renderProposalList();
}
function closeReview(): void {
  review.id = undefined;
  review.blocked = false;
  standardUi?.closeReview();
  renderProposalList();
}
/** The decisions of the review. A refusal that the person can act on stays in the review instead of the error box. */
const reviewHandlers: ReviewHandlers = {
  accept: async (request) => {
    const result = await decide({
      method: "accept",
      args: {
        id: request.id,
        reviewedVersion: request.version,
        ...(request.variant === undefined ? {} : { variant: request.variant }),
        ...(request.units ? { units: request.units } : {}),
        ...(request.comment ? { comment: request.comment } : {}),
      },
    });
    if (result.ok) reviewDecided([request.id]);
    return result;
  },
  reject: async (request) => {
    const result = await decide({
      method: "reject",
      args: { ids: [...request.ids], ...(request.comment ? { comment: request.comment } : {}) },
    });
    if (result.ok) reviewDecided(request.ids);
    return result;
  },
  later: () => closeReview(),
};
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
}
/** A decision of the user on its way to the extension host, with the arguments of its request. */
type DecisionCall = { method: "accept"; args: HostArgs<"accept"> } | { method: "reject"; args: HostArgs<"reject"> };
/**
 * Sends a decision to the extension host, which applies it, and marks the proposals while it runs so that the list and
 * the review show it. A decision that ends the review closes it and opens the next proposal that waits (L10).
 */
async function decide(request: DecisionCall): Promise<ReviewResult> {
  const ids = request.method === "accept" ? [request.args.id] : request.args.ids;
  if (accepting() || ids.some((id) => inbox.rejecting.has(id)))
    return { ok: false, message: "ほかの提案を処理しています。終わってからもう一度お試しください。" };
  if (request.method === "accept") lock.localAccept = request.args.id;
  else for (const id of ids) inbox.rejecting.add(id);
  updateAcceptance();
  renderProposalList();
  try {
    await sync.chain;
    const result = request.method === "accept" ? await call("accept", request.args) : await call("reject", request.args);
    if (result.ok) clearError();
    return result;
  } catch (error) {
    return { ok: false, message: error instanceof Error ? error.message : String(error) };
  } finally {
    if (request.method === "accept") lock.localAccept = null;
    else for (const id of ids) inbox.rejecting.delete(id);
    updateAcceptance();
    renderProposalList();
  }
}
/** Closes the review once its proposals are decided, and opens the next proposal that waits for a decision (L10). */
function reviewDecided(ids: readonly string[]): void {
  closeReview();
  const next = inbox.proposals.find((proposal) => !ids.includes(proposal.id));
  if (next) requestReview(next.id);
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
    reject.textContent = reject.disabled ? "差し戻し中…" : "差し戻す";
    reject.dataset.proposal = proposal.id;
    reject.onclick = () => {
      void decide({ method: "reject", args: { ids: [proposal.id] } }).then((result) => {
        if (!result.ok) showError(new Error(result.message));
      });
    };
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
    // The open review compares the proposal with the whole document, which it takes again with the new version.
    review.id !== undefined ||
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
    if (!reviewing() && !root.inert && document.activeElement === document.body && ui?.state.mode.kind !== "text") ui?.focus();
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
        reviewOpen: reviewing() !== undefined,
        accepting: accepting() !== null,
        canShow: (trigger) => canvas.canShowProposal({ trigger }),
      })
    ) {
      if (reviewing() === undefined && review.id !== undefined && (review.id === message.id || review.id === revises))
        review.id = undefined;
      // A new proposal from the agent does not take over the view while the person works. It waits in the list.
      if (!inbox.proposals.some((p) => p.id === message.id))
        inbox.proposals = [...inbox.proposals, { id: message.id, label: message.label }];
      inbox.unseen.add(message.id);
      renderProposalList();
      // An open review says how many proposals wait for it, so it hears about the one that just arrived (L10).
      const open = reviewing();
      if (open !== undefined && open !== message.id && accepting() === null) requestReview(open);
      return;
    }
    if (message.version !== sync.version) {
      // 画面の文書が追いつくまで待つ。install後に載せ直した提案を取り直す。
      review.id = message.id;
      return;
    }
    if (!inbox.proposals.some((p) => p.id === message.id)) inbox.proposals = [...inbox.proposals, { id: message.id, label: message.label }];
    if (message.review) showReview(message.id, message.review);
    else renderProposalList();
  } else if (message.kind === "proposals") {
    inbox.proposals = message.proposals;
    renderProposalList();
    // The open review follows every change of the proposals: a revision of another one, a withdrawal, or how many
    // wait for it (L10). A decision of this view closes the review itself, so it does not ask again here.
    const open = reviewing();
    if (accepting() || inbox.rejecting.size) return;
    if (open !== undefined) requestReview(open);
    else if (review.id !== undefined && !inbox.proposals.some((p) => p.id === review.id)) review.id = undefined;
  }
});
void call("state")
  .then(async (state) => {
    install(state);
    await call("ready");
  })
  .catch(showError);

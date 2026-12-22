import { createDocumentEditor, getFontChoices, SlideCanvas } from "@ptica/canvas";
import { Editor as BasicEditor, type Deck as StoredDeck } from "@ptica/core";
import {
  failureNotice,
  type ProposalListHandlers,
  type ReviewHandlers,
  type ReviewInput,
  type ReviewResult,
  StandardEditor,
  type StandardEditorOptions,
} from "@ptica/editor-ui";
import type { Editor, EditorOptions, ImageAsset, Operation } from "@ptica/extension-office/model";
import { itemProposals, nextProposal, type ProposalListInput, proposalArrival, remainingReview, reviewAfterClose } from "@ptica/llm-tools";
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
 * live in the extension host, which sends each one as the plain data of `reviewInput`. Only the standard layout has
 * the review screen.
 */
const review: {
  /**
   * The proposal the open review shows, or the one it waits for: what is left of a comparison after a decision, or a
   * proposal whose review came for a newer version than the view shows.
   */
  id: string | undefined;
  /** The proposals the open review decides on, such as every proposal of a comparison. A review that stopped keeps them. */
  reviewed: readonly string[];
  /**
   * The proposals of the open review that came back stopped while the view looked for what is left of it, so that the
   * search ends even when the list it reads is behind the host.
   */
  gone: readonly string[];
} = { id: undefined, reviewed: [], gone: [] };
/** The proposal the editor shows the review of, if any. */
const reviewing = (): string | undefined => standardUi?.reviewId;
/** The proposals as the AI tab lists them, and what this view knows about them on top of what the host sends. */
const inbox: {
  /** The list the extension built with `proposalListInput`, which the AI tab draws. */
  list: ProposalListInput;
  /** Proposals that arrived while the person was working and that they have not reviewed yet. */
  unseen: Set<string>;
  /** The decisions the view has already told the person about, so that a notice shows once (T1–T3, T5). */
  told: Set<string>;
} = { list: { items: [], rebuild: [], history: [] }, unseen: new Set(), told: new Set() };
/**
 * The decision in progress, by this view or by the extension host, with the proposals it has closed so far. They are
 * told together once it ends, and the review moves on then (T1–T3, L10). `refresh` marks that the document or the
 * proposals changed meanwhile, so the review is drawn again once the decision ends, also when it was refused.
 */
let decision: DecisionInProgress | undefined;
type DecisionInProgress = { closed: string[]; refresh: boolean };
/** Every proposal the list holds, waiting or not, which the view marks as seen. */
function listed(list: ProposalListInput): string[] {
  return [...list.items.flatMap(itemProposals), ...list.rebuild.map((entry) => entry.id)];
}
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
    // Stop the key from going on to VS Code, so that Chromium's paste without formatting reaches the editing area.
    event.stopPropagation();
  }
});
/**
 * While a proposal is being applied, and while one is reviewed, the history keys must not reach VS Code, which takes
 * the keys that reach the window: the review suspends editing so that the proposal the person is looking at keeps
 * applying (U3), and an undo during an accept would race with it. The review's own text fields, such as the comment,
 * keep their own undo. Other undos still reach the extension, and the review then says it cannot be applied.
 */
document.addEventListener("keydown", (event) => {
  const history = (event.ctrlKey || event.metaKey) && /^[zy]$/i.test(event.key);
  if (!(accepting() ? event.key === "Escape" || history : reviewing() !== undefined && history)) return;
  event.stopPropagation();
  if (!accepting() && event.target instanceof Element && event.target.matches("textarea, input")) return;
  event.preventDefault();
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
 * With the standard editor its red notice shows it (T6). The bare canvas has none, so the page's box shows it.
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
  // Only an error goes: a notice about a decision stays for its time, even when the document arrives again.
  if (standardUi) {
    if (standardUi.notice?.kind === "error") standardUi.dismissNotice();
  } else document.getElementById("error")!.replaceChildren();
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
  // A view that opens again lists the decisions of its first document without telling them.
  const fresh = receiveProposals(state.proposals, { quiet: !ui });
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
  renderProposalList();
  // The review is drawn again on the new document, or opens now that the view has caught up.
  follow(fresh);
  clearError();
}
/**
 * Shows a proposal in the editor's review screen. Into a review that is open it swaps in place, keeping the comment,
 * the checks and the scroll position: a revision (R12), what is left of a comparison (K2-8), or why it stopped (B3).
 */
function showReview(id: string, input: ReviewInput): void {
  if (!standardUi) return;
  review.id = id;
  review.gone = [];
  // A review that stopped keeps the proposals it showed, with a revision that arrived blocked in place of the one it
  // revises.
  if (!input.blocked) review.reviewed = input.proposals.map((proposal) => proposal.id);
  else review.reviewed = review.reviewed.map((shown) => (input.revisions.some((revision) => revision.id === shown) ? id : shown));
  // What the review shows does not wait behind it, such as the revision of the other side of a comparison.
  for (const proposal of [id, ...review.reviewed]) inbox.unseen.delete(proposal);
  if (standardUi.reviewId !== undefined) standardUi.updateReview(input);
  else standardUi.openReview(input, reviewHandlers, { resolveAssetUrl: assetUrl });
  renderProposalList();
}
function closeReview(): void {
  review.id = undefined;
  review.reviewed = review.gone = [];
  standardUi?.closeReview();
  renderProposalList();
}
/** The decisions of the review. A refusal that the person can act on stays in the review instead of the error box. */
const reviewHandlers: ReviewHandlers = {
  accept: (request) =>
    decide({
      method: "accept",
      args: {
        id: request.id,
        reviewedVersion: request.version,
        ...(request.variant === undefined ? {} : { variant: request.variant }),
        ...(request.units ? { units: request.units } : {}),
        ...(request.comment ? { comment: request.comment } : {}),
      },
    }),
  reject: (request) =>
    decide({ method: "reject", args: { ids: [...request.ids], ...(request.comment ? { comment: request.comment } : {}) } }),
  // あとで確認 and 一覧を見る only close the review. The notice says how many wait, and 確認する opens the first one that
  // waits when it is pressed (T4, B4).
  later: () => {
    closeReview();
    standardUi?.notifyWaiting(inbox.list.items.length, () => {
      const next = nextProposal(inbox.list);
      if (next) requestReview(next);
    });
  },
};
function requestReview(id: string): void {
  inbox.unseen.delete(id);
  void call("showProposal", { id }).catch(showError);
}
/**
 * Draws the open review again on the current document, or asks for the review the view waits for: a revision, why it
 * stopped, what is left of it, or how many proposals wait. A decision in progress keeps the request until it ends.
 */
function refreshReview(): void {
  const id = review.id ?? reviewing();
  if (id === undefined) return;
  if (decision) decision.refresh = true;
  else requestReview(id);
}
/**
 * The document or the proposals changed, and `fresh` are the decisions on them the person has not been told about.
 * They are told now and the review follows them, or the decision in progress does both once it ends.
 */
function follow(fresh: readonly string[]): void {
  if (fresh.length && !decision) ended(fresh);
  else {
    decision?.closed.push(...fresh);
    refreshReview();
  }
}
function updateAcceptance(): void {
  const id = accepting();
  root.inert = lock.renaming || id !== null;
}
/** A decision of the user on its way to the extension host, with the arguments of its request. */
type DecisionCall = { method: "accept"; args: HostArgs<"accept"> } | { method: "reject"; args: HostArgs<"reject"> };
/**
 * Sends a decision to the extension host, which applies it, and holds the editor while an accept runs. What the
 * decision closed is told together once it ends, and the review moves on then (L10). A refusal comes back in the
 * editor's words; the host's own words are for developers, so they stay in the console.
 */
async function decide(request: DecisionCall): Promise<ReviewResult> {
  if (accepting() || decision) return { ok: false, message: "ほかの提案を処理しています。終わってからもう一度お試しください。" };
  const current: DecisionInProgress = { closed: [], refresh: false };
  decision = current;
  if (request.method === "accept") lock.localAccept = request.args.id;
  updateAcceptance();
  try {
    await sync.chain;
    const result = request.method === "accept" ? await call("accept", request.args) : await call("reject", request.args);
    if (result.ok) {
      clearError();
      return { ok: true };
    }
    console.warn("The proposal was not decided:", result.message);
    return { ok: false, ...(result.revised ? { revised: true } : result.changed ? { changed: true } : {}) };
  } catch (error) {
    console.warn("The decision failed:", error);
    return { ok: false };
  } finally {
    if (request.method === "accept") lock.localAccept = null;
    updateAcceptance();
    if (decision === current) endDecision();
  }
}
/** Ends the decision in progress: tells what it closed and moves the review on, or draws it again on what changed. */
function endDecision(): void {
  const { closed, refresh } = decision ?? { closed: [], refresh: false };
  decision = undefined;
  renderProposalList();
  if (closed.length) ended(closed);
  else if (refresh) refreshReview();
}
/** The list's own buttons: open a review, apply a small proposal from its card, or send proposals back at once (U5). */
const listHandlers: ProposalListHandlers = {
  review: (id) => requestReview(id),
  accept: (id) => {
    void decide({ method: "accept", args: { id } }).then((result) => {
      if (!result.ok) standardUi?.notify(failureNotice("accept"));
    });
  },
  reject: (ids) => {
    void decide({ method: "reject", args: { ids: [...ids] } }).then((result) => {
      if (!result.ok) standardUi?.notify(failureNotice("reject"));
    });
  },
};
/**
 * Takes the proposals the extension sent and returns the decisions in it that the person has not been told about.
 * `quiet` records them without returning them, such as for the first document of a view that opens again.
 */
function receiveProposals(list: ProposalListInput, { quiet = false }: { quiet?: boolean } = {}): string[] {
  inbox.list = list;
  // The list the host sends says which proposals are left; a decided one is no longer new. A proposal that has just
  // arrived is marked before its list does, so only this message takes the marks away.
  const ids = listed(list);
  for (const id of inbox.unseen) if (!ids.includes(id)) inbox.unseen.delete(id);
  // Oldest first, in the order they closed, as the playground hears of them: a chain's base before its continuation.
  const fresh = list.history
    .filter((entry) => !inbox.told.has(entry.id))
    .map((entry) => entry.id)
    .reverse();
  for (const entry of list.history) inbox.told.add(entry.id);
  return quiet ? [] : fresh;
}
/**
 * Proposals closed together, by a decision of the person or because the agent withdrew one. The editor tells it in
 * one notice, and the review follows as `reviewAfterClose` says, as in the playground: it goes on with what is left of
 * its proposals (K2-8, R9), ends and opens the next one that waits (L10), or is drawn again to say why it stopped (B3)
 * or how many proposals wait (B4).
 */
function ended(closed: readonly string[]): void {
  if (!standardUi) return;
  const list = inbox.list;
  const open = reviewing();
  const reviewed = open === undefined ? [] : review.reviewed;
  // In the order the person saw them, such as the steps of a chain, oldest first.
  const seen = (id: string) => (reviewed.includes(id) ? reviewed.indexOf(id) : reviewed.length);
  const decisions = closed.flatMap((id) => list.history.filter((entry) => entry.id === id)).sort((a, b) => seen(a.id) - seen(b.id));
  standardUi.notifyDecision(decisions, { rebuild: list.rebuild, undo: () => ui?.undo() });
  if (open === undefined) return;
  const step = reviewAfterClose(list, closed, open, reviewed);
  if (step.kind === "refresh") refreshReview();
  else if (step.kind === "rest") {
    review.id = step.id;
    requestReview(step.id);
  } else {
    closeReview();
    if (step.next !== undefined) requestReview(step.next);
  }
}
/** Draws the proposals in the AI tab, so that they can be applied and sent back after the review closes too. */
function renderProposalList(): void {
  if (!standardUi) return;
  standardUi.showProposals(inbox.list, listHandlers, { unseen: [...inbox.unseen] });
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
    // An accept that the extension started, such as with the ptica.acceptProposal command, is told once it ends too.
    if (message.id !== null) decision ??= { closed: [], refresh: false };
    else if (lock.localAccept === null && decision) endDecision();
  } else if (message.kind === "file_state") {
    standardUi?.setFileState(message);
  } else if (message.kind === "focus_canvas") {
    // When the tab is chosen and no control has the focus, the canvas takes the keyboard.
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
  } else if (message.kind === "proposal") {
    // The images stay for an accept that the host starts later, which does not send them again.
    receiveImages(message.images);
    // The review screen belongs to the standard editor. The canvas layout is a bare canvas for a host that builds the
    // rest of its UI itself, so a proposal waits there until the host decides, such as with the ptica.acceptProposal
    // command.
    if (!standardUi || !ui) return;
    const input = message.review;
    // A proposal that was decided ends its review where the decision is told, so a review of it that comes late
    // shows nothing.
    if (input?.blocked?.reason === "closed") return;
    // A revision takes the place of the proposal it revises, in the review and in the list.
    const revises = message.replaces;
    if (revises !== undefined) inbox.unseen.delete(revises);
    const open = reviewing();
    // The proposal under review on a newer version, a revision of it, or what the review waits for (K2-8).
    const awaited = review.id !== undefined && (review.id === message.id || review.id === revises);
    const action = proposalArrival({
      reviewing: open,
      revises: open !== undefined && (open === message.id || open === revises || awaited),
      accepting: accepting() !== null || decision !== undefined,
      canShow: ui.canShowProposal({ trigger: "explicit" }),
    });
    if (action === "queue") {
      if (open === undefined && awaited) review.id = undefined;
      inbox.unseen.add(message.id);
      renderProposalList();
      // An open review says how many proposals wait for it, so it hears about the one that just arrived (B4, L10), and
      // it shows a revision of the other side of a comparison (R12).
      if (open !== undefined) refreshReview();
      return;
    }
    if (message.version !== sync.version) {
      // Wait for the view's document to catch up. The view asks for the proposal again once it has (see install).
      review.id = message.id;
      return;
    }
    if (!input) renderProposalList();
    else if (!input.blocked) showReview(message.id, input);
    else if (open === undefined) {
      // A proposal that cannot be applied opens no review, as in the playground: it waits in the list with the reason.
      if (awaited) review.id = undefined;
      inbox.unseen.add(message.id);
      renderProposalList();
    } else {
      // The open review goes on with what is left of it, such as the other side of a comparison (R9), or says why it
      // stopped.
      const gone = [...review.gone, message.id];
      const rest = remainingReview(inbox.list, gone, review.reviewed);
      if (rest === undefined) showReview(message.id, input);
      else {
        review.id = rest;
        review.gone = gone;
        requestReview(rest);
      }
    }
  } else if (message.kind === "proposals") {
    const fresh = receiveProposals(message.proposals);
    renderProposalList();
    // The open review follows every change of the proposals: a decision on them, a withdrawal, or how many wait for it
    // (L10).
    follow(fresh);
  }
});
void call("state")
  .then(async (state) => {
    install(state);
    await call("ready");
  })
  .catch(showError);

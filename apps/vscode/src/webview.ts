import { createDocumentEditor, getFontChoices, SlideCanvas } from "@ptica/canvas";
import { Editor as BasicEditor } from "@ptica/core/engine";
import { StandardEditor, type StandardEditorOptions } from "@ptica/editor-ui";
import { resolveOfficeDrawing } from "@ptica/extension-office";
import { officeCanvasOptions } from "@ptica/extension-office/canvas";
import type { Deck, Editor, EditorOptions, ExtensionRegistry, ImageAsset, Operation } from "@ptica/extension-office/model";
import { disposeRenderedSlide, prepareCustomAssets, prepareImportedTables, renderSlide } from "@ptica/extension-office/renderer";
import type { LayoutCommand } from "@ptica/llm-tools";
import { base64 } from "./base64.ts";
import { mountCanvasToolbar } from "./canvas-toolbar.ts";
import { vscodeEditorUi } from "./editor-ui.ts";
import { editorOptions, storeDocument } from "./extensions.ts";
import { replacesImages } from "./image-transfer.ts";
import { imageMetadata, prepareImage } from "./mcp-image.ts";
import { inspectView, layoutView, measureView, renderView } from "./mcp-view.ts";
import type { DocumentPatch, Reply, Request, Snapshot } from "./protocol.ts";
import { RenderCache } from "./render-cache.ts";
import type { ProposalPreview } from "./view-data.ts";

declare function acquireVsCodeApi(): { postMessage(message: unknown): void };
const vscode = acquireVsCodeApi();
const editorUi = vscodeEditorUi();
const { sdk } = editorUi;
const extensions = sdk.extensions as unknown as ExtensionRegistry;
const customRenderers = sdk.customRenderers;
/** 拡張ホストから届く文書は保存用。描画・検査はOfficeの描画用へ解決してから行う。 */
const drawing = (deck: Deck) => resolveOfficeDrawing(deck);
/** StandardEditor を通らない Canvas と文書の差し替えも、SDK の構成で Editor を作る。 */
function documentEditor(deck: Deck): Editor {
  // The Editor checks the document and its drawing view, so storing does not check them again.
  return createDocumentEditor(storeDocument(sdk, deck, { validate: false }), {
    document,
    extensions,
    createEditor: (stored, options) => createEditor(stored, editorOptions(sdk, options)),
  });
}
const pending = new Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>();
let sequence = 0,
  version = 0,
  generation = 0;
let chain: Promise<void> = Promise.resolve();
let ui: SlideCanvas | undefined, standardUi: StandardEditor | undefined, queued: Snapshot | undefined;
let renaming = false;
let reviewing: string | undefined;
let proposals: { id: string; label: string }[] = [];
let localChanges = 0;
let receivePatch: ((operations: readonly Operation[]) => void) | undefined;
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
  const data = receivedImages[asset.id] ?? ui?.imageBytes(asset.id);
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
  if (
    (key === "ArrowUp" || key === "ArrowDown") &&
    !event.defaultPrevented &&
    !event.ctrlKey &&
    !event.metaKey &&
    !event.altKey &&
    !event.shiftKey &&
    !event.isComposing &&
    !ui.selection.length &&
    !ui.textEditing &&
    !ui.interacting &&
    ui.previewId === null &&
    target.matches(".pg-canvas") &&
    ui.layout.surface.contains(target)
  ) {
    event.preventDefault();
    event.stopPropagation();
    ui.selectSlide(ui.slideIndex + (key === "ArrowUp" ? -1 : 1));
    return;
  }
  if (
    (event.ctrlKey || event.metaKey) &&
    event.shiftKey &&
    !event.altKey &&
    key.toLowerCase() === "v" &&
    ui.textEditing &&
    target.closest('[contenteditable="true"]')
  ) {
    // VS Codeへのキー転送を止め、Chromiumの「書式なしで貼り付け」を編集領域に届ける。
    event.stopPropagation();
  }
});
function call(method: string, args?: unknown): Promise<unknown> {
  const id = ++sequence;
  return new Promise((resolve, reject) => {
    pending.set(id, { resolve, reject });
    vscode.postMessage({ kind: "request", id, method, args, extensions: extensions.capabilities() });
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
function bytes(images: Record<string, number[]>): Record<string, Uint8Array> {
  return Object.fromEntries(Object.entries(images).map(([id, data]) => [id, new Uint8Array(data)]));
}
function receiveImages(images: Record<string, number[]>): void {
  if (!Object.keys(images).length) return;
  Object.assign(receivedImages, bytes(images));
  invalidatePng();
}
function install(state: Snapshot): void {
  if (state.version < version) return;
  if (state.extensions) extensions.assertCapabilities(state.extensions);
  receiveImages(state.images);
  if (ui?.busy) {
    queued = state;
    return;
  }
  if (state.proposals) proposals = state.proposals;
  generation++;
  version = state.version;
  if (ui) {
    ui.setDocument(documentEditor(state.deck), receivedImages, { preserveView: true });
  } else {
    const options: StandardEditorOptions = {
      ...editorUi,
      deck: state.deck,
      images: receivedImages,
      width: 960,
      title: state.title ?? "プレゼンテーション",
      fitToViewport: true,
      createEditor,
      files: {
        loadDocumentSource: async () => {
          const data = (await call("loadDocumentSource")) as { deck: Deck; images: Record<string, number[]> } | null;
          return data
            ? { deck: data.deck, images: Object.fromEntries(Object.entries(data.images).map(([id, bytes]) => [id, new Uint8Array(bytes)])) }
            : undefined;
        },
        newDocument: () => {
          void chain.then(() => call("newDocument")).catch(showError);
        },
        importPptx: () => {
          void call("importPptx").catch(showError);
        },
        download: (data, name) => {
          void chain.then(() => call("download", { data: Array.from(data), name })).catch(showError);
        },
        rename: async (name) => {
          if (ui?.busy) throw new Error("IME変換を確定してから名前を変更してください");
          renaming = true;
          root.inert = true;
          try {
            await chain;
            return (await call("rename", { name })) as string;
          } finally {
            renaming = false;
            root.inert = false;
          }
        },
        save: () => chain.then(() => call("save")),
        open: () => {
          void call("open").catch(showError);
        },
        exportPptx: () => {
          void chain.then(() => call("exportPptx")).catch(showError);
        },
      },
    };
    if (document.body.dataset.layout === "canvas")
      ui = new SlideCanvas(root, {
        ...officeCanvasOptions,
        ...options,
        customRenderers,
        editor: documentEditor(state.deck),
        images: receivedImages,
      });
    else {
      standardUi = new StandardEditor(root, options);
      ui = standardUi.canvas;
    }
    if (!standardUi)
      mountCanvasToolbar(root, ui, () => {
        void chain.then(() => call("save")).catch(showError);
      });
  }
  root.inert = renaming || Boolean(state.restoring);
  if (standardUi)
    standardUi.setFileState({
      ...(state.title === undefined ? {} : { title: state.title }),
      ...(state.dirty === undefined ? {} : { dirty: state.dirty }),
    });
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
  if (reviewing && proposals.some((p) => p.id === reviewing)) void call("showProposal", { id: reviewing }).catch(showError);
  else if (reviewing) closeReview();
  clearError();
}
function closeReview(): void {
  for (const node of document.querySelectorAll<HTMLElement>("#proposal .cx-slide")) disposeRenderedSlide(node);
  document.getElementById("proposal")?.remove();
  reviewing = undefined;
  root.hidden = false;
}
/** 処理中の反映・破棄。反映には時間がかかるので、終わるまで同じ提案のボタンを押せなくする。 */
const deciding = new Set<string>();
function decide(method: "accept" | "reject", id: string, button?: HTMLButtonElement): void {
  if (deciding.has(id)) return;
  deciding.add(id);
  const buttons = [...document.querySelectorAll<HTMLButtonElement>(`button[data-proposal="${CSS.escape(id)}"]`)];
  const labels = buttons.map((b) => [b, b.textContent, b.disabled] as const);
  for (const b of buttons) b.disabled = true;
  if (button) button.textContent = method === "accept" ? "反映中…" : "破棄中…";
  void chain
    .then(() => call(method, { id }))
    .then(clearError, showError)
    .finally(() => {
      deciding.delete(id);
      // 反映・破棄に成功すれば確認画面と一覧から消える。失敗して残ったボタンだけを元に戻す。
      for (const [b, text, disabled] of labels) {
        b.textContent = text;
        b.disabled = disabled;
      }
    });
}
/** AIタブに未承認の提案を並べ、確認画面を閉じた後も反映・破棄できるようにする。 */
function renderProposalList(): void {
  if (!standardUi) return;
  standardUi.aside.querySelector(".pg-ai-proposals")?.remove();
  standardUi.aside.querySelector(".pg-ai-welcome")?.toggleAttribute("hidden", proposals.length > 0);
  if (!proposals.length) return;
  const section = document.createElement("section");
  section.className = "pg-ai-proposals";
  const heading = document.createElement("h3");
  heading.textContent = `未承認の提案（${proposals.length}件）`;
  const list = document.createElement("ul");
  for (const proposal of proposals) {
    const item = document.createElement("li");
    const label = document.createElement("span");
    label.textContent = proposal.label;
    const show = document.createElement("button");
    show.textContent = "確認";
    show.className = "pg-primary";
    show.onclick = () => void call("showProposal", { id: proposal.id }).catch(showError);
    const reject = document.createElement("button");
    reject.textContent = "破棄";
    reject.dataset.proposal = proposal.id;
    reject.onclick = () => decide("reject", proposal.id, reject);
    item.append(label, show, reject);
    list.append(item);
  }
  section.append(heading, list);
  standardUi.aside.prepend(section);
}
function createEditor(deck: Deck, options: EditorOptions): Editor {
  let receiving = false;
  type Batch = { operations: Operation[]; images: Record<string, number[]>; count: number; typing: string | undefined };
  let waiting: Batch | undefined;
  class MirrorEditor extends BasicEditor {
    override undo(): null {
      waiting = undefined;
      chain = chain
        .then(async () => {
          await call("undo");
        })
        .catch(showError);
      return null;
    }
    override redo(): null {
      waiting = undefined;
      chain = chain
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
  const editor = new MirrorEditor(deck, {
    ...options,
    historyLimit: 0,
    deriveOperations: (next, changes, previous) => (receiving ? [] : (options.deriveOperations?.(next, changes, previous) ?? [])),
  });
  receivePatch = (operations) => {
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
    localChanges++;
    const ownGeneration = generation;
    const images: Record<string, number[]> = {};
    for (const op of event.operations)
      if (op.type === "insertAsset") {
        const data = ui?.imageBytes(op.asset.id);
        if (data) images[op.asset.id] = Array.from(data);
      }
    const first = event.operations[0];
    const typing =
      first?.type === "replaceText" &&
      event.operations.every(
        (op) =>
          "elementId" in op && op.elementId === first.elementId && ["replaceText", "setElementProps", "setTextBodyProps"].includes(op.type),
      )
        ? JSON.stringify([first.elementId, first.cellId ?? null])
        : undefined;
    if (typing && waiting?.typing === typing) {
      waiting.operations.push(...event.operations);
      waiting.count++;
      return;
    }
    const batch: Batch = { operations: [...event.operations], images, count: 1, typing };
    waiting = typing ? batch : undefined;
    chain = chain
      .then(async () => {
        if (waiting === batch) waiting = undefined;
        if (generation !== ownGeneration) return;
        try {
          const reply = (await call("transact", { baseVersion: version, operations: batch.operations, images: batch.images })) as {
            version: number;
            operations?: Operation[];
            images?: Record<string, number[]>;
          };
          // The host adds the fallback images of the changed charts when it commits. A document taken in meanwhile has them.
          if (reply.operations?.length && generation === ownGeneration) {
            receiveImages(reply.images ?? {});
            try {
              receivePatch?.(reply.operations);
            } catch {
              install((await call("state")) as Snapshot);
              return;
            }
          }
          version = reply.version;
        } catch (error) {
          const state = (await call("state")) as Snapshot;
          install(state);
          showError(error);
        }
      })
      .catch(showError)
      .finally(() => {
        localChanges -= batch.count;
      });
  });
  return editor;
}
function installPatch(patch: DocumentPatch): void {
  if (patch.version <= version) return;
  // The canvas reads images from receivedImages, so new images can be added while the operations are applied.
  const replacing = replacesImages(receivedImages, patch.images);
  receiveImages(patch.images);
  if (!ui || ui.busy || queued || root.hidden || replacing || localChanges || version !== patch.baseVersion) {
    void call("state")
      .then((state) => install(state as Snapshot))
      .catch(showError);
    return;
  }
  try {
    receivePatch?.(patch.operations);
    version = patch.version;
  } catch (error) {
    void call("state")
      .then((state) => install(state as Snapshot))
      .catch(showError);
    showError(error);
  }
}

async function handle(request: Request): Promise<unknown> {
  if (request.method === "prepare_custom") {
    const state = request.args as Snapshot;
    receiveImages(state.images);
    const prepared = await prepareCustomAssets(state.deck, receivedImages, { document, customRenderers });
    const existing = new Set(state.deck.assets.map((asset) => asset.id));
    return {
      version: state.version,
      deck: prepared.deck,
      images: Object.fromEntries(
        prepared.deck.assets.filter((asset) => !existing.has(asset.id)).map((asset) => [asset.id, Array.from(prepared.images[asset.id]!)]),
      ),
    };
  }
  if (request.method === "decode_image") {
    const { assetId, images } = request.args as { assetId: string; images: Record<string, number[]> };
    receiveImages(images);
    try {
      const image = await prepareImage(new File([receivedImages[assetId]! as Uint8Array<ArrayBuffer>], assetId), document);
      return { ...imageMetadata(image), ...(image.vector ? { vector: imageMetadata(image.vector), png: Array.from(image.bytes) } : {}) };
    } catch (error) {
      delete receivedImages[assetId];
      throw error;
    }
  }
  if (request.method === "list_fonts")
    return { fonts: await getFontChoices(document, (request.args as { families?: string[] } | undefined)?.families) };
  if (request.method === "flush") {
    await chain;
    if (ui?.busy) throw new Error("IME変換を確定してから保存してください");
    return true;
  }
  if (request.method === "auto_save_ready") {
    await chain;
    return Boolean(ui && !ui.busy);
  }
  if (request.method === "inspect_slide" || request.method === "render_slide") {
    const { state, slideId, width } = request.args as { state: Snapshot; slideId: string; width: number };
    receiveImages(state.images);
    if (request.method === "inspect_slide") return { version: state.version, ...(await inspectView(state.deck, slideId)) };
    await document.fonts.ready;
    const key = JSON.stringify([state.deck, slideId, width, innerWidth, innerHeight, devicePixelRatio]);
    const data = await pngCache.get(key, async () =>
      base64(await renderView(state.deck, slideId, width, { customRenderers, resolveAssetUrl: assetUrl })),
    );
    return { version: state.version, mimeType: "image/png", data };
  }
  if (request.method === "layout") {
    const { deck, command } = request.args as { deck: Deck; command: LayoutCommand };
    try {
      return await layoutView(deck, command, extensions);
    } catch (error) {
      return { error: error instanceof Error ? error.message : String(error) };
    }
  }
  if (request.method === "measure") return measureView(request.args as ProposalPreview);
  if (request.method === "prepare_imported_tables") {
    return prepareImportedTables(request.args as Deck, { document });
  }
  throw new Error("不明なホスト要求です");
}
window.addEventListener("message", (event) => {
  const message = event.data as
    | Reply
    | Request
    | { kind: "state"; state: Snapshot }
    | { kind: "patch"; patch: DocumentPatch }
    | { kind: "file_state"; title: string; dirty: boolean; restoring: boolean }
    | { kind: "focus_canvas" }
    | { kind: "release_image"; id: string }
    | { kind: "proposal"; id: string; label: string; version: number; proposal: ProposalPreview; images: Record<string, number[]> };
  if (message.kind === "file_state") {
    root.inert = renaming || message.restoring;
    standardUi?.setFileState(message);
  } else if (message.kind === "focus_canvas") {
    // タブを選んだときにフォーカスする操作欄がなければ、キャンバスをキーボードの入口にする。
    if (!root.hidden && !root.inert && document.activeElement === document.body && !ui?.textEditing) ui?.focus();
  } else if (message.kind === "release_image") delete receivedImages[message.id];
  else if (message.kind === "reply") {
    const p = pending.get(message.id);
    pending.delete(message.id);
    if (message.error) p?.reject(new Error(message.error));
    else p?.resolve(message.value);
  } else if (message.kind === "state") install(message.state);
  else if (message.kind === "patch") installPatch(message.patch);
  else if (message.kind === "request")
    void handle(message).then(
      (value) => vscode.postMessage({ kind: "reply", id: message.id, value }),
      (error) => vscode.postMessage({ kind: "reply", id: message.id, error: String(error) }),
    );
  else if (message.kind === "proposal" && ui) {
    receiveImages(message.images);
    if (message.version !== version) {
      // 画面の文書が追いつくまで待つ。install後に載せ直した提案を取り直す。
      reviewing = message.id;
      return;
    }
    if (!proposals.some((p) => p.id === message.id)) proposals = [...proposals, { id: message.id, label: message.label }];
    renderProposalList();
    showReview(message.id, message.label, message.proposal);
  }
});
/** 変更前と変更後を並べ、変わった要素に枠を付ける。追加・削除したスライドも示す。 */
function showReview(id: string, label: string, proposal: ProposalPreview): void {
  if (!ui) return;
  const previous = document.getElementById("proposal");
  const scroll = previous?.dataset.id === id ? document.scrollingElement?.scrollTop : undefined;
  for (const node of previous?.querySelectorAll<HTMLElement>(".cx-slide") ?? []) disposeRenderedSlide(node);
  previous?.remove();
  reviewing = id;
  const panel = document.createElement("section");
  panel.id = "proposal";
  panel.dataset.id = id;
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
  const before = ui.editor.deck,
    after = proposal.preview;
  const beforeIds = new Set(before.slides.map((s) => s.id)),
    afterIds = new Set(after?.slides.map((s) => s.id) ?? []);
  const changed = new Set(proposal.changes.slides);
  for (const s of before.slides) if (!afterIds.has(s.id)) changed.add(s.id);
  for (const s of after?.slides ?? []) if (!beforeIds.has(s.id)) changed.add(s.id);
  let targets = [...(after?.slides ?? []).map((s) => s.id), ...before.slides.filter((s) => !afterIds.has(s.id)).map((s) => s.id)].filter(
    (s) => changed.has(s),
  );
  if (!targets.length && after && proposal.changes.deck) targets = after.slides.map((s) => s.id);
  const added = targets.filter((s) => !beforeIds.has(s)).length,
    removed = targets.filter((s) => !afterIds.has(s)).length;
  const detail = document.createElement("p");
  detail.textContent = after
    ? proposal.changes.orderOnly
      ? "スライドの順序が変わります。"
      : `${targets.length}枚のスライドに変更があります${added || removed ? `（追加${added}枚・削除${removed}枚）` : ""}。枠で囲んだ要素が変わります。`
    : "文書の更新と競合しています。AIに読み直しを依頼するか、提案を破棄してください。";
  reviewHeader.append(detail);
  const buttons: [string, (button: HTMLButtonElement) => void, string?][] = [
    ["提案を反映", (button) => decide("accept", id, button), "pg-primary"],
    ["提案を破棄", (button) => decide("reject", id, button)],
    ["あとで確認", closeReview],
  ];
  for (const [text, run, className] of buttons) {
    const button = document.createElement("button");
    button.textContent = text;
    button.onclick = () => run(button);
    if (text !== "あとで確認") button.dataset.proposal = id;
    if (className) button.className = className;
    button.disabled = text === "提案を反映" && !after;
    reviewHeader.append(button);
  }
  const width = Math.max(200, Math.min(640, (document.documentElement.clientWidth - 112) / 2));
  const render = (deck: Deck, slideId: string, title: string) => {
    const column = document.createElement("figure");
    const caption = document.createElement("figcaption");
    caption.textContent = title;
    column.append(caption);
    const slide = deck.slides.find((s) => s.id === slideId);
    if (!slide) {
      const empty = document.createElement("div");
      empty.className = "pg-review-empty";
      empty.style.width = `${width}px`;
      empty.style.aspectRatio = `${deck.slideSize.cx} / ${deck.slideSize.cy}`;
      empty.textContent = title === "変更前" ? "（新しいスライド）" : "（削除されます）";
      column.append(empty);
      return column;
    }
    const view = renderSlide(drawing(deck), drawing(deck).slides.find((s) => s.id === slideId)!, {
      document,
      customRenderers,
      width,
      resolveAssetUrl: assetUrl,
    });
    for (const elementId of proposal.changes.elements)
      for (const node of view.querySelectorAll(`[data-element-id="${CSS.escape(elementId)}"]`)) node.classList.add("pg-review-changed");
    const frame = document.createElement("div");
    frame.className = "pg-review-slide";
    frame.append(view);
    column.append(frame);
    return column;
  };
  for (const slideId of targets) {
    const row = document.createElement("div");
    row.className = "pg-review-row";
    const index = (after?.slides ?? before.slides).findIndex((s) => s.id === slideId);
    const caption = document.createElement("h3");
    caption.textContent = !beforeIds.has(slideId)
      ? `スライド ${index + 1}（追加）`
      : !afterIds.has(slideId)
        ? `スライド ${before.slides.findIndex((s) => s.id === slideId) + 1}（削除）`
        : `スライド ${index + 1}`;
    const pair = document.createElement("div");
    pair.className = "pg-review-pair";
    pair.append(render(before, slideId, "変更前"));
    if (after) pair.append(render(after, slideId, "変更後"));
    row.append(caption, pair);
    panel.append(row);
  }
  root.hidden = true;
  if (scroll !== undefined && document.scrollingElement) document.scrollingElement.scrollTop = scroll;
  else reviewHeader.querySelector<HTMLButtonElement>("button:not(:disabled)")?.focus();
}
// 外部更新でIMEを切らず、確定後にホストの結果を表示する。
setInterval(() => {
  if (queued && !ui?.busy) {
    const state = queued;
    queued = undefined;
    install(state);
  }
}, 30);
void call("state")
  .then(async (state) => {
    install(state as Snapshot);

    await call("ready");
  })
  .catch(showError);

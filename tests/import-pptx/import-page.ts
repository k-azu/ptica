import { textKeys } from "@ptica/canvas";
import { locateElement } from "@ptica/extension-office/app-api";
import { Editor, type SlideElement } from "@ptica/extension-office/model";
import type { ImportResult } from "@ptica/ooxml";
import { createSlideView, refreshTextLayout } from "@ptica/renderer/adapter";
import { TextEditing, type TextEditingLabels } from "@ptica/text-editor";
import { officeRenderOptions } from "../fixtures/office-render-options.ts";
import { officeSdk } from "../fixtures/office-sdk.ts";
import type { ImportWorkerMessage } from "./import-worker.ts";

const labels: TextEditingLabels = {
  typing: "Typing",
  textFormat: "Text format",
  paragraphFormat: "Paragraph format",
  listLevel: "List level",
};

let editor: Editor | undefined,
  editing: TextEditing | undefined,
  cancelPending: (() => void) | undefined,
  unsubscribe: (() => void) | undefined;
let urls: Record<string, string> = {};
let currentImages: Record<string, Uint8Array> = {};
let generation = 0;
let phase = "idle";
let selectCurrentSlide: ((index: number) => void) | undefined;
const host = document.createElement("main");
document.body.append(host);
const turn = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
const flatten = (els: SlideElement[]): SlideElement[] => els.flatMap((el) => (el.type === "group" ? flatten(el.children) : [el]));

const api = {
  async run(bytes: Uint8Array) {
    cancelPending?.();
    const request = ++generation;
    let canceled = false;
    let committed = false;
    let rejectWorker: ((reason: Error) => void) | undefined;
    const check = () => {
      if (canceled || request !== generation) throw new Error("インポートをキャンセルしました");
    };
    const yieldControl = async () => {
      check();
      await turn();
      check();
    };
    const nextUrls: Record<string, string> = {};
    const staging = document.createElement("div");
    staging.style.cssText = "position:absolute;left:0;top:0;visibility:hidden;pointer-events:none";
    const worker = new Worker("/import-worker.js", { type: "module" });
    phase = "converting";
    cancelPending = () => {
      canceled = true;
      worker.terminate();
      rejectWorker?.(new Error("インポートをキャンセルしました"));
    };
    try {
      const result = await new Promise<ImportResult>((resolve, reject) => {
        rejectWorker = reject;
        let pending: ImportResult | undefined;
        worker.onerror = (event) => reject(new Error(event.message));
        worker.onmessageerror = () => reject(new Error("Workerの変換結果を受信できません"));
        worker.onmessage = (event: MessageEvent<ImportWorkerMessage>) => {
          const data = event.data;
          if (data.type === "error") reject(new Error(data.error));
          else if (data.type === "start") pending = data.result;
          else if (!pending) reject(new Error("Workerの変換結果の順序が不正です"));
          else if (data.type === "slides") pending.deck.slides.push(...data.slides);
          else resolve(pending);
        };
        worker.postMessage(bytes, [bytes.buffer]);
      });
      rejectWorker = undefined;
      worker.terminate();
      worker.onmessage = null;
      worker.onerror = null;
      worker.onmessageerror = null;
      // 描画のコールバックにresultを残すと、Editorへコピー済みの入力文書も保持される。
      const { images, diagnostics } = result;
      check();
      phase = "initializing";
      const next = await Editor.create(result.deck, { yieldControl });
      await yieldControl();
      phase = "rendering";
      const view = createSlideView(
        officeRenderOptions({
          width: 1280,
          resolveAssetUrl: (asset) =>
            (nextUrls[asset.id] ??= URL.createObjectURL(new Blob([images[asset.id]!.slice().buffer], { type: asset.mimeType }))),
        }),
      );
      const first = next.deck.slides[0];
      if (first) view.update(next.deck, first);
      staging.append(view.element);
      document.body.append(staging);
      await yieldControl();
      document.body.getBoundingClientRect();
      await document.fonts.ready;
      await Promise.all([...staging.querySelectorAll("img")].map((img) => img.decode()));
      await yieldControl();
      refreshTextLayout(view.element);
      await frame();
      check();
      editing?.detach();
      editing = undefined;
      unsubscribe?.();
      for (const url of Object.values(urls)) URL.revokeObjectURL(url);
      urls = nextUrls;
      editor = next;
      currentImages = images;
      host.replaceChildren(view.element);
      committed = true;
      cancelPending = undefined;
      phase = "ready";
      let slideIndex = 0;
      const render = () => {
        if (editing?.busy) return;
        const held = editing?.held;
        if (first) view.update(next.deck, next.deck.slides[slideIndex]!);
        if (editing) {
          const node = view.element.querySelector<HTMLElement>(
            `[data-element-id="${editing.elementId}"] ${editing.cellId ? `[data-cell-id="${editing.cellId}"] ` : ""}.cx-text`,
          );
          if (node) editing.attach(node, held);
        }
      };
      selectCurrentSlide = (index) => {
        if (!Number.isInteger(index) || !next.deck.slides[index]) throw new Error("スライドがありません");
        editing?.detach();
        editing = undefined;
        slideIndex = index;
        render();
      };
      unsubscribe = next.subscribe(render);
      view.element.ondblclick = (event) => {
        const id = (event.target as Element).closest<HTMLElement>("[data-element-id]")?.dataset.elementId;
        if (!id) return;
        const el = locateElement(next.deck, id)?.element;
        const cellId = (event.target as Element).closest<HTMLElement>("[data-cell-id]")?.dataset.cellId;
        if (!el || (el.type !== "table" && (el.type !== "shape" || !el.text))) return;
        if (el.type === "table" && (!cellId || !el.cells.some((cell) => cell.id === cellId))) return;
        editing?.detach();
        editing = new TextEditing({
          editor: next,
          labels,
          keyOf: (event) => textKeys.find(event),
          elementId: id,
          ...(el.type === "table" && cellId ? { cellId } : {}),
          onSettled: render,
        });
        render();
        editing.focus();
      };
      await frame();
      await frame();
      const elements = next.deck.slides.flatMap((s) => flatten(s.elements));
      return {
        slides: next.deck.slides.length,
        assets: next.deck.assets.length,
        diagnostics,
        firstTextId: elements.find((e) => e.type === "shape" && e.text)?.id ?? null,
      };
    } finally {
      worker.terminate();
      staging.remove();
      if (!committed) for (const url of Object.values(nextUrls)) URL.revokeObjectURL(url);
      if (request === generation) {
        cancelPending = undefined;
        if (!committed) phase = "idle";
      }
    }
  },
  cancel() {
    cancelPending?.();
  },
  selectSlide(index: number) {
    if (!selectCurrentSlide) throw new Error("文書がありません");
    selectCurrentSlide(index);
  },
  getPhase() {
    return phase;
  },
  save() {
    if (!editor) throw new Error("文書がありません");
    return Array.from(officeSdk.saveDocument(editor.deck, currentImages));
  },
  getDeck() {
    return editor?.deck;
  },
  undo() {
    return editor?.undo();
  },
  redo() {
    return editor?.redo();
  },
};
Object.assign(window, { importTest: api });
export type ImportPage = typeof api;

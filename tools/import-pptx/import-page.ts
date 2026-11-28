import { saveDocument } from "../../packages/extension-office/src/document.ts";
import { Editor, locateElement, type SlideElement } from "../../packages/extension-office/src/model.ts";
import type { ImportResult } from "../../packages/extension-office/src/pptx.ts";
import { createSlideView, refreshTextLayout } from "../../packages/extension-office/src/renderer.ts";
import { TextEditing } from "../../packages/text-editor/src/index.ts";
import type { ImportWorkerMessage } from "./import-worker.ts";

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
  async run(bytes: Uint8Array, options: { trace?: boolean } = {}) {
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
    const started = performance.now();
    if (options.trace) performance.mark(`import:${request}:converting`);
    const tasks: number[] = [];
    const taskEntries: { start: number; duration: number }[] = [];
    const markers = [{ time: started, phase: "converting" }];
    const mark = (nextPhase: string) => {
      phase = nextPhase;
      markers.push({ time: performance.now(), phase: nextPhase });
      if (options.trace) performance.mark(`import:${request}:${nextPhase}`);
    };
    const collect = (e: PerformanceEntry) => {
      if (e.startTime + e.duration < started) return;
      tasks.push(e.duration);
      taskEntries.push({ start: e.startTime, duration: e.duration });
    };
    const observer = new PerformanceObserver((list) => {
      for (const e of list.getEntries()) collect(e);
    });
    observer.observe({ type: "longtask" });
    const worker = new Worker("/import-worker.js", { type: "module" });
    phase = "converting";
    cancelPending = () => {
      canceled = true;
      worker.terminate();
      rejectWorker?.(new Error("インポートをキャンセルしました"));
    };
    try {
      const { result, convertMs } = await new Promise<{ result: ImportResult; convertMs: number }>((resolve, reject) => {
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
          else resolve({ result: pending, convertMs: data.convertMs });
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
      const received = performance.now();
      check();
      mark("initializing");
      let resumed = performance.now(),
        maxEditorChunkMs = 0;
      const next = await Editor.create(result.deck, {
          yieldControl: async () => {
            maxEditorChunkMs = Math.max(maxEditorChunkMs, performance.now() - resumed);
            await yieldControl();
            resumed = performance.now();
          },
        }),
        initialized = performance.now();
      maxEditorChunkMs = Math.max(maxEditorChunkMs, initialized - resumed);
      await yieldControl();
      mark("rendering");
      const view = createSlideView({
        width: 1280,
        resolveAssetUrl: (asset) =>
          (nextUrls[asset.id] ??= URL.createObjectURL(new Blob([images[asset.id]!.slice().buffer], { type: asset.mimeType }))),
      });
      const first = next.deck.slides[0];
      if (first) view.update(next.deck, first);
      staging.append(view.element);
      document.body.append(staging);
      await yieldControl();
      document.body.getBoundingClientRect();
      await document.fonts.ready;
      await Promise.all([...staging.querySelectorAll("img")].map((img) => img.decode()));
      await yieldControl();
      refreshTextLayout(view.element, { fontsChanged: true });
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
      mark("ready");
      let slideIndex = 0;
      const render = () => {
        if (editing?.busy) return;
        if (first) view.update(next.deck, next.deck.slides[slideIndex]!);
        if (editing) {
          const node = view.element.querySelector<HTMLElement>(
            `[data-element-id="${editing.elementId}"] ${editing.cellId ? `[data-cell-id="${editing.cellId}"] ` : ""}.cx-text`,
          );
          if (node) editing.attach(node);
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
        editing = new TextEditing({ editor: next, elementId: id, ...(el.type === "table" && cellId ? { cellId } : {}), onSettled: render });
        render();
      };
      await frame();
      await frame();
      const ready = performance.now();
      await turn();
      for (const e of observer.takeRecords()) if (e.startTime <= ready) collect(e);
      const elements = next.deck.slides.flatMap((s) => flatten(s.elements));
      return {
        convertMs,
        transferAndStartupMs: received - started - convertMs,
        editorMs: initialized - received,
        maxEditorChunkMs,
        renderMs: ready - initialized,
        readyMs: ready - started,
        maxLongTaskMs: Math.max(0, ...tasks),
        longTasks: taskEntries.map((task) => ({
          duration: task.duration,
          phases: markers
            .filter((m, i) => m.time <= task.start + task.duration && (markers[i + 1]?.time ?? Infinity) >= task.start)
            .map((m) => m.phase),
        })),
        slides: next.deck.slides.length,
        assets: next.deck.assets.length,
        characters: elements
          .flatMap((e) => (e.type === "table" ? e.cells.map((cell) => cell.text) : e.type === "shape" && e.text ? [e.text] : []))
          .reduce(
            (sum, text) =>
              sum +
              text.paragraphs.reduce((n, p) => n + p.inlines.reduce((m, i) => m + (i.type === "text" ? [...i.text].length : 0), 0), 0),
            0,
          ),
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
      observer.disconnect();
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
    return Array.from(saveDocument(editor.deck, currentImages));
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

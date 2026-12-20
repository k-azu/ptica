import { type ChangeEvent, OperationError } from "@ptica/core/app-api";
import type { SlideCanvas } from "./slide-canvas.ts";

export type CanvasPluginUpdate = { kind: "view" } | { kind: "document"; event: ChangeEvent } | { kind: "replace"; preserveView: boolean };

export interface CanvasPluginContext {
  readonly canvas: SlideCanvas;
  readonly document: Document;
  /** スライドと同じ拡大率の表示層。座標はCanvasのrenderWidthに対応するpx。本文DOMには混ぜない。 */
  readonly layer: HTMLElement;
}

export interface CanvasPluginInstance {
  /** 文書を変更せず、表示と一時状態を更新する。 */
  update?(change: CanvasPluginUpdate): void;
  /** trueで入力を消費する。文書変更はcanvas.execute/executeCommandを使う。 */
  handleKeyDown?(event: KeyboardEvent): boolean;
  dispose(): void;
}

export interface CanvasPlugin {
  id: string;
  /** 大きい値が先。同じ値は登録順。 */
  priority?: number;
  /** インスタンスはCanvasごとに生成する。 */
  create(context: CanvasPluginContext): CanvasPluginInstance;
}

export function validateCanvasPlugins(plugins: readonly CanvasPlugin[]): void {
  const ids = new Set<string>();
  for (const plugin of plugins) {
    if (!/^[A-Za-z0-9][A-Za-z0-9._:-]{0,127}$/.test(plugin.id) || ids.has(plugin.id))
      throw new OperationError(ids.has(plugin.id) ? "duplicate-id" : "invalid-id", `The plugin ID is invalid or used twice: ${plugin.id}`);
    if (!Number.isFinite(plugin.priority ?? 0))
      throw new OperationError("invalid-plugin", `The plugin priority must be a finite number: ${plugin.id}`);
    ids.add(plugin.id);
  }
}

/** 拡張の例外を入力処理や他の拡張の破棄から隔離する。 */
interface PluginEntry {
  id: string;
  layer: HTMLElement;
  instance: CanvasPluginInstance;
}

export class CanvasPlugins {
  readonly element: HTMLElement;
  readonly #entries: PluginEntry[] = [];
  #disposed = false;
  #updating = false;
  readonly report: (id: string, error: unknown) => void;
  constructor(canvas: SlideCanvas, document: Document, plugins: readonly CanvasPlugin[], report: (id: string, error: unknown) => void) {
    this.report = report;
    this.element = document.createElement("div");
    this.element.className = "cx-plugin-layer";
    Object.assign(this.element.style, { position: "absolute", inset: "0", pointerEvents: "none" });
    for (const plugin of [...plugins].sort((a, b) => (b.priority ?? 0) - (a.priority ?? 0))) {
      const layer = document.createElement("div");
      layer.dataset.canvasPlugin = plugin.id;
      Object.assign(layer.style, { position: "absolute", inset: "0", pointerEvents: "none" });
      this.element.append(layer);
      try {
        const instance = plugin.create(Object.freeze({ canvas, document, layer }));
        this.#entries.push({ id: plugin.id, layer, instance });
      } catch (error) {
        layer.remove();
        this.#report(plugin.id, error);
      }
    }
  }
  #report(id: string, error: unknown): void {
    try {
      this.report(id, error);
    } catch (reportError) {
      console.error(reportError);
    }
  }
  update(change: CanvasPluginUpdate): void {
    if (this.#disposed || this.#updating) return;
    this.#updating = true;
    try {
      for (const entry of [...this.#entries]) {
        if (this.#disposed) break;
        try {
          entry.instance.update?.(change);
        } catch (error) {
          this.#remove(entry);
          this.#report(entry.id, error);
        }
      }
    } finally {
      this.#updating = false;
    }
  }
  keyDown(event: KeyboardEvent): boolean {
    if (this.#disposed) return false;
    for (const entry of [...this.#entries]) {
      try {
        if (entry.instance.handleKeyDown?.(event) || event.defaultPrevented || this.#disposed) return true;
      } catch (error) {
        this.#remove(entry);
        this.#report(entry.id, error);
        // 一部の処理が済んだキーを標準操作へ流して二重に確定しない。
        return true;
      }
    }
    return false;
  }
  #remove(entry: PluginEntry): void {
    const index = this.#entries.indexOf(entry);
    if (index < 0) return;
    this.#entries.splice(index, 1);
    try {
      entry.instance.dispose();
    } catch (error) {
      this.#report(entry.id, error);
    } finally {
      entry.layer.remove();
    }
  }
  dispose(): void {
    if (this.#disposed) return;
    this.#disposed = true;
    for (const entry of [...this.#entries].reverse()) this.#remove(entry);
    this.element.remove();
  }
}

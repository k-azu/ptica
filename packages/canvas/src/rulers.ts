import { EMU_PER_CM } from "@ptica/core/app-api";

const SIZE = 20;
/** 字下げのドラッグの刻み（0.1cm）。 */
const INDENT_STEP = EMU_PER_CM / 10;

interface RulerView {
  /** スライドの左上の、ルーラーの層から見た位置（px）。 */
  left: number;
  top: number;
  /** 画面の1pxあたりのEMU。 */
  emuPerPx: number;
  size: { cx: number; cy: number };
  /** 選択中の要素の範囲（EMU）。ルーラーに帯で示す。 */
  selection?: { x: number; y: number; cx: number; cy: number } | undefined;
  /** 編集中の段落の字下げ。本文の左端（EMU）からの位置。 */
  indent?: { textLeft: number; marginLeft: number; indent: number } | undefined;
}

/** The colors of the theme. They follow VS Code, so every drawing reads them again. */
const COLORS = {
  outside: "var(--pg-canvas)",
  slide: "var(--pg-bg)",
  selection: "var(--pg-selected)",
  text: "var(--pg-muted)",
} as const;

/** The labels count centimeters from the middle of the slide, as in PowerPoint, and need the width of two digits. */
function tickStep(pxPerCm: number): number {
  return pxPerCm >= 18 ? 1 : pxPerCm >= 7 ? 2 : 5;
}

/** スライドの上と左の目盛り。文書には保存しない。 */
export class CanvasRulers {
  readonly #doc: Document;
  readonly #top: HTMLCanvasElement;
  readonly #left: HTMLCanvasElement;
  readonly #corner: HTMLElement;
  readonly #markers: Record<"first" | "hanging", HTMLElement>;
  readonly #change: (marginLeft: number, indent: number) => void;
  readonly #probe: HTMLElement;
  readonly #themeObserver: MutationObserver | undefined;
  #size = { width: 0, height: 0 };
  #view: RulerView | undefined;
  #drag: { marker: "first" | "hanging"; x: number; marginLeft: number; indent: number } | undefined;

  constructor(layer: HTMLElement, change: (marginLeft: number, indent: number) => void) {
    this.#doc = layer.ownerDocument;
    this.#change = change;
    const strip = (name: string) => {
      const canvas = this.#doc.createElement("canvas");
      canvas.className = `pg-ruler pg-ruler-${name}`;
      canvas.setAttribute("aria-hidden", "true");
      canvas.hidden = true;
      layer.append(canvas);
      return canvas;
    };
    this.#top = strip("top");
    this.#left = strip("left");
    this.#corner = this.#doc.createElement("div");
    this.#corner.className = "pg-ruler-corner";
    this.#corner.hidden = true;
    layer.append(this.#corner);
    const marker = (kind: "first" | "hanging", label: string) => {
      const node = this.#doc.createElement("div");
      node.className = `pg-ruler-marker pg-ruler-marker-${kind}`;
      node.dataset.marker = kind;
      node.title = label;
      node.setAttribute("aria-label", label);
      node.hidden = true;
      // 本文の編集のフォーカスと選択を保つ。
      node.addEventListener("pointerdown", (event) => this.#start(event, kind));
      node.addEventListener("pointermove", this.#move);
      node.addEventListener("pointerup", this.#end);
      node.addEventListener("pointercancel", this.#cancel);
      layer.append(node);
      return node;
    };
    this.#markers = { first: marker("first", "1行目の位置"), hanging: marker("hanging", "本文の位置") };
    // Canvasは var() と color-mix() を解釈できないので、計算済みの色へ解決するための要素を置く。
    this.#probe = this.#doc.createElement("span");
    this.#probe.hidden = true;
    layer.append(this.#probe);
    // VSCodeは配色の変更をhtmlのstyleとbodyのclassで伝える。操作を待たずに描き直す。
    const Observer = this.#doc.defaultView?.MutationObserver;
    if (Observer) {
      this.#themeObserver = new Observer(() => {
        if (this.#view) this.update(this.#view, this.#size.width, this.#size.height);
      });
      for (const node of [this.#doc.documentElement, this.#doc.body])
        this.#themeObserver.observe(node, { attributes: true, attributeFilter: ["class", "style"] });
    }
  }

  dispose(): void {
    this.#themeObserver?.disconnect();
  }

  #color(value: string): string {
    this.#probe.style.color = value;
    return this.#doc.defaultView!.getComputedStyle(this.#probe).color;
  }

  hide(): void {
    this.#view = undefined;
    // Rendering calls this on every keystroke. Setting the attribute again invalidates the editor's :has() styles.
    for (const node of [this.#top, this.#left, this.#corner, ...Object.values(this.#markers)]) if (!node.hidden) node.hidden = true;
  }

  update(view: RulerView, width: number, height: number): void {
    this.#view = view;
    this.#size = { width, height };
    this.#corner.hidden = false;
    this.#draw(this.#top, width, SIZE, view.left, view.size.cx, view, "x");
    this.#draw(this.#left, SIZE, height, view.top, view.size.cy, view, "y");
    if (!this.#drag) this.#placeMarkers();
  }

  #draw(canvas: HTMLCanvasElement, width: number, height: number, start: number, length: number, view: RulerView, axis: "x" | "y"): void {
    canvas.hidden = false;
    const ratio = this.#doc.defaultView?.devicePixelRatio ?? 1;
    canvas.width = Math.round(width * ratio);
    canvas.height = Math.round(height * ratio);
    canvas.style.width = `${width}px`;
    canvas.style.height = `${height}px`;
    const context = canvas.getContext("2d");
    if (!context) return;
    context.scale(ratio, ratio);
    const horizontal = axis === "x";
    const extent = horizontal ? width : height;
    const px = (emu: number) => start + emu / view.emuPerPx;
    context.fillStyle = this.#color(COLORS.outside);
    context.fillRect(0, 0, width, height);
    const band = (from: number, to: number, color: string) => {
      context.fillStyle = color;
      if (horizontal) context.fillRect(from, 0, to - from, SIZE);
      else context.fillRect(0, from, SIZE, to - from);
    };
    band(px(0), px(length), this.#color(COLORS.slide));
    const selection = view.selection;
    if (selection) {
      const [at, size] = horizontal ? [selection.x, selection.cx] : [selection.y, selection.cy];
      band(px(at), px(at + size), this.#color(COLORS.selection));
    }
    const center = px(length / 2);
    const pxPerCm = EMU_PER_CM / view.emuPerPx;
    const step = tickStep(pxPerCm);
    context.fillStyle = context.strokeStyle = this.#color(COLORS.text);
    context.font = `12px ${this.#doc.defaultView!.getComputedStyle(this.#probe).fontFamily}`;
    context.textAlign = "center";
    context.textBaseline = "middle";
    context.beginPath();
    const first = Math.floor(-center / pxPerCm / step) * step;
    for (let cm = first; center + cm * pxPerCm <= extent; cm += step) {
      const at = center + cm * pxPerCm;
      if (cm % (step * 2) === 0 || step === 1) {
        if (horizontal) context.fillText(String(Math.abs(cm)), at, SIZE / 2);
        else {
          context.save();
          context.translate(SIZE / 2, at);
          context.rotate(-Math.PI / 2);
          context.fillText(String(Math.abs(cm)), 0, 0);
          context.restore();
        }
      }
      const half = at + (pxPerCm * step) / 2;
      if (pxPerCm * step >= 24) {
        if (horizontal) {
          context.moveTo(half, SIZE - 6);
          context.lineTo(half, SIZE);
        } else {
          context.moveTo(SIZE - 6, half);
          context.lineTo(SIZE, half);
        }
      }
    }
    context.stroke();
  }

  #placeMarkers(): void {
    const view = this.#view;
    const indent = view?.indent;
    this.#markers.first.hidden = this.#markers.hanging.hidden = !indent;
    if (!view || !indent) return;
    const px = (emu: number) => view.left + (indent.textLeft + emu) / view.emuPerPx;
    this.#markers.first.style.left = `${px(indent.marginLeft + indent.indent)}px`;
    this.#markers.hanging.style.left = `${px(indent.marginLeft)}px`;
  }

  #start(event: PointerEvent, marker: "first" | "hanging"): void {
    const indent = this.#view?.indent;
    if (!indent) return;
    event.preventDefault();
    event.stopPropagation();
    (event.target as HTMLElement).setPointerCapture?.(event.pointerId);
    this.#drag = { marker, x: event.clientX, marginLeft: indent.marginLeft, indent: indent.indent };
  }

  /** 本文の位置を動かしても1行目は動かない（PowerPointのぶら下げの印と同じ）。 */
  #values(event: PointerEvent): { marginLeft: number; indent: number } | undefined {
    const drag = this.#drag,
      view = this.#view;
    if (!drag || !view) return undefined;
    const delta = Math.round(((event.clientX - drag.x) * view.emuPerPx) / INDENT_STEP) * INDENT_STEP;
    if (drag.marker === "first") return { marginLeft: drag.marginLeft, indent: Math.max(-drag.marginLeft, drag.indent + delta) };
    const first = drag.marginLeft + drag.indent;
    const marginLeft = Math.max(0, drag.marginLeft + delta);
    return { marginLeft, indent: first - marginLeft };
  }

  #move = (event: PointerEvent): void => {
    const values = this.#values(event);
    const view = this.#view;
    if (!values || !view?.indent) return;
    this.#view = { ...view, indent: { ...view.indent, ...values } };
    this.#placeMarkers();
  };

  #end = (event: PointerEvent): void => {
    const values = this.#values(event);
    this.#drag = undefined;
    if (values) this.#change(values.marginLeft, values.indent);
  };

  #cancel = (): void => {
    this.#drag = undefined;
    this.#placeMarkers();
  };
}

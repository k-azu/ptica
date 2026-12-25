import type { CanvasDrawingContext } from "@ptica/canvas";
import { KeyTable, passesOn } from "@ptica/editor-ui";
import { createFreeform, type FreeformNode } from "./freeform.ts";

export const freeformKeys = new KeyTable({
  finish: [{ key: "Enter", shift: "any" }],
  close: [{ key: "c", shift: "any" }],
  addPoint: [{ key: " ", shift: "any" }],
  move: [
    { key: "ArrowUp", shift: "any" },
    { key: "ArrowDown", shift: "any" },
    { key: "ArrowLeft", shift: "any" },
    { key: "ArrowRight", shift: "any" },
  ],
  removePoint: [
    { key: "Backspace", shift: "any" },
    { key: "Delete", shift: "any", alias: true },
    { key: "z", mod: true },
  ],
  cancel: [{ key: "Escape", shift: "any" }],
});

export function drawFreeform(context: CanvasDrawingContext) {
  const drawing = new FreeformDrawing({
    ...context,
    finish: (nodes, closed) => context.finish(createFreeform(`freeform-${crypto.randomUUID()}`, nodes, closed), "自由曲線の作成"),
  });
  context.signal.addEventListener("abort", () => drawing.cancel(), { once: true });
}

interface DrawingOptions {
  canvas: HTMLElement;
  surface: HTMLElement;
  size: { cx: number; cy: number };
  finish(nodes: FreeformNode[], closed: boolean): void;
  cancel(): void;
}

/** 確定するまで文書へ触れない自由曲線の作成セッション。 */
class FreeformDrawing {
  private nodes: FreeformNode[] = [];
  private cursor: { x: number; y: number };
  private dragging: number | undefined;
  private ended = false;
  private layer: HTMLDivElement;
  private svg: SVGSVGElement;
  private controls: HTMLDivElement;
  private minHeight: string;
  private options: DrawingOptions;
  constructor(options: DrawingOptions) {
    this.options = options;
    const { canvas, size } = options,
      doc = canvas.ownerDocument;
    this.cursor = { x: Math.round(size.cx / 2), y: Math.round(size.cy / 2) };
    this.minHeight = canvas.style.minHeight;
    canvas.style.minHeight = `${(canvas.clientWidth * size.cy) / size.cx}px`;
    this.layer = doc.createElement("div");
    this.layer.className = "pg-freeform-drawing";
    this.layer.setAttribute("aria-label", "自由曲線を作成中");
    this.svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
    this.svg.classList.add("pg-freeform-preview");
    this.svg.setAttribute("viewBox", `0 0 ${size.cx} ${size.cy}`);
    this.svg.setAttribute("aria-hidden", "true");
    const controls = doc.createElement("div");
    this.controls = controls;
    controls.className = "pg-freeform-tools";
    controls.setAttribute("data-freeform-controls", "");
    const help = doc.createElement("span");
    help.className = "pg-freeform-help";
    help.textContent = "クリックで点・ドラッグで曲線。Enterで確定、Cで閉じる、Escで取消。矢印＋Spaceでも点を追加";
    controls.append(help);
    for (const [label, run, className] of [
      ["自由曲線を確定", () => this.finish(false), "pg-outline"],
      ["閉じて確定", () => this.finish(true), "pg-outline"],
      ["自由曲線を取り消す", () => this.cancel(), ""],
    ] as const) {
      const button = doc.createElement("button");
      button.type = "button";
      button.className = className;
      button.textContent = label;
      button.onclick = run;
      controls.append(button);
    }
    controls.addEventListener("pointerdown", (e) => e.stopPropagation());
    this.layer.append(this.svg);
    canvas.append(this.layer);
    options.surface.append(controls);
    options.surface.addEventListener("scroll", this.positionControls);
    doc.defaultView!.addEventListener("resize", this.positionControls);
    canvas.focus({ preventScroll: true });
    options.surface.addEventListener("pointerdown", this.down, true);
    options.surface.addEventListener("pointermove", this.move, true);
    options.surface.addEventListener("pointerup", this.up, true);
    options.surface.addEventListener("pointercancel", this.pointerCancel, true);
    doc.addEventListener("dblclick", this.doubleClick, true);
    doc.addEventListener("keydown", this.key, true);
    this.render();
  }
  private canvasScale(): number {
    const width = this.options.canvas.getBoundingClientRect().width;
    return width > 0 ? this.options.size.cx / width : 1;
  }
  private point(e: PointerEvent) {
    const box = this.options.canvas.getBoundingClientRect(),
      k = box.width > 0 ? this.options.size.cx / box.width : 1;
    return { x: Math.round((e.clientX - box.left) * k), y: Math.round((e.clientY - box.top) * k) };
  }
  private down = (e: PointerEvent) => {
    // A press outside the slide belongs to what is there. The points stay, and the person goes on.
    if (!this.options.canvas.contains(e.target as Node)) return;
    if ((e.target as Element).closest("[data-freeform-controls]") || e.button !== 0) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    this.options.canvas.focus({ preventScroll: true });
    if (e.detail > 1 && this.nodes.length >= 2) {
      this.finish(false);
      return;
    }
    const point = this.point(e),
      first = this.nodes[0];
    const tolerance = 8 * this.canvasScale();
    if (first && this.nodes.length >= 3 && Math.hypot(first.x - point.x, first.y - point.y) <= tolerance) {
      this.finish(true);
      return;
    }
    if (this.nodes.length >= 1000) return;
    this.nodes.push(point);
    this.dragging = e.pointerId;
    // The curve goes on where the pointer leaves the surface.
    this.options.canvas.setPointerCapture?.(e.pointerId);
    this.cursor = point;
    this.render();
  };
  private move = (e: PointerEvent) => {
    if (!this.options.canvas.contains(e.target as Node) && this.dragging === undefined) return;
    if ((e.target as Element).closest("[data-freeform-controls]")) return;
    this.cursor = this.point(e);
    if (this.dragging === e.pointerId) {
      const node = this.nodes.at(-1)!;
      node.outgoing = this.cursor;
      node.incoming = { x: node.x * 2 - this.cursor.x, y: node.y * 2 - this.cursor.y };
    }
    this.render();
  };
  private up = (e: PointerEvent) => {
    if (this.dragging !== e.pointerId) return;
    e.stopImmediatePropagation();
    this.dragging = undefined;
    this.render();
  };
  /** The browser took the press back, as for a gesture, and with it the point that it put. */
  private pointerCancel = (e: PointerEvent) => {
    if (this.dragging !== e.pointerId) return;
    this.dragging = undefined;
    this.nodes.pop();
    this.render();
  };
  private doubleClick = (e: MouseEvent) => {
    if (!this.options.canvas.contains(e.target as Node) || (e.target as Element).closest("[data-freeform-controls]")) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    const a = this.nodes.at(-2),
      b = this.nodes.at(-1);
    if (a && b && a.x === b.x && a.y === b.y) this.nodes.pop();
    this.finish(false);
  };
  private key = (e: KeyboardEvent) => {
    if (e.isComposing || e.altKey) return;
    // The focus can be in a field or on a button elsewhere, which has its own keys.
    const { surface } = this.options;
    if (!surface.contains(e.target as Node) && e.target !== surface.ownerDocument.body) return;
    const command = freeformKeys.find(e);
    if ((e.ctrlKey || e.metaKey) && !command) return;
    const control = (e.target as Element).closest("[data-freeform-controls]");
    if (control && ["Enter", " ", "Tab"].includes(e.key)) return;
    const delta = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
    if (command === "cancel") this.cancel();
    else if (command === "finish") this.finish(false);
    else if (command === "close") this.finish(true);
    else if (command === "removePoint") {
      this.nodes.pop();
      this.dragging = undefined;
    } else if (command === "addPoint" && this.nodes.length < 1000) this.nodes.push({ ...this.cursor });
    else if (delta) {
      const step = this.canvasScale() * (e.shiftKey ? 10 : 1);
      this.cursor = { x: Math.round(this.cursor.x + delta[0]! * step), y: Math.round(this.cursor.y + delta[1]! * step) };
    } else if (e.key === "Tab" || passesOn(e)) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    if (!this.ended) this.render();
  };
  private render() {
    const doc = this.svg.ownerDocument;
    this.positionControls();
    const screenScale = this.canvasScale();
    const path = doc.createElementNS(this.svg.namespaceURI, "path");
    let d = this.nodes.length ? `M ${this.nodes[0]!.x} ${this.nodes[0]!.y}` : "";
    for (let i = 1; i < this.nodes.length; i++) {
      const a = this.nodes[i - 1]!,
        b = this.nodes[i]!;
      d +=
        a.outgoing || b.incoming
          ? ` C ${a.outgoing?.x ?? a.x} ${a.outgoing?.y ?? a.y} ${b.incoming?.x ?? b.x} ${b.incoming?.y ?? b.y} ${b.x} ${b.y}`
          : ` L ${b.x} ${b.y}`;
    }
    if (this.nodes.length && this.dragging === undefined) d += ` L ${this.cursor.x} ${this.cursor.y}`;
    path.setAttribute("d", d);
    path.setAttribute("fill", "none");
    path.setAttribute("stroke", "currentColor");
    path.setAttribute("stroke-width", String(screenScale * 2));
    this.svg.replaceChildren(path);
    for (const p of [...this.nodes, this.cursor]) {
      const mark = doc.createElementNS(this.svg.namespaceURI, "circle");
      mark.setAttribute("cx", String(p.x));
      mark.setAttribute("cy", String(p.y));
      mark.setAttribute("r", String(screenScale * 4));
      mark.setAttribute("fill", "currentColor");
      this.svg.append(mark);
    }
    const buttons = this.controls.querySelectorAll("button");
    buttons[0]!.disabled = this.nodes.length < 2;
    buttons[1]!.disabled = this.nodes.length < 3;
  }
  private positionControls = () => {
    const box = this.options.surface.getBoundingClientRect();
    Object.assign(this.controls.style, {
      left: `${Math.max(0, box.left) + 8}px`,
      top: `${Math.max(0, box.top) + 8}px`,
      width: `${Math.max(120, Math.min(760, box.width - 32))}px`,
    });
  };
  private stop() {
    this.ended = true;
    const doc = this.options.canvas.ownerDocument;
    this.options.surface.removeEventListener("pointerdown", this.down, true);
    this.options.surface.removeEventListener("pointermove", this.move, true);
    this.options.surface.removeEventListener("pointerup", this.up, true);
    this.options.surface.removeEventListener("pointercancel", this.pointerCancel, true);
    doc.removeEventListener("dblclick", this.doubleClick, true);
    doc.removeEventListener("keydown", this.key, true);
    this.options.surface.removeEventListener("scroll", this.positionControls);
    doc.defaultView!.removeEventListener("resize", this.positionControls);
    this.options.canvas.style.minHeight = this.minHeight;
    this.layer.remove();
    this.controls.remove();
  }
  private finish(closed: boolean) {
    if (this.nodes.length < (closed ? 3 : 2)) return;
    this.stop();
    this.options.finish(this.nodes, closed);
  }
  cancel() {
    if (!this.ended) {
      this.stop();
      this.options.cancel();
    }
  }
}

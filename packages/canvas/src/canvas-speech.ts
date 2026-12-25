// What a person who uses a screen reader hears: every element of the slide with its kind, its content and its place, and
// in short what a step did.
//
// One live region says all of it. The words come from what differs between the state that the person heard about last
// and the state now, so many steps in between, as in a drag or while a key is held, make one message.
import {
  type Deck,
  EMU_PER_CM,
  type Frame,
  isLineGeometry,
  isSlide,
  type SlideElement,
  selectionFrame,
  slideSpace,
  type TextBody,
} from "@ptica/core/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { type CanvasModel, sameIds, shownSurface, siblingIds, slideElements } from "./canvas-state.ts";
import { placeholderPrompt } from "./labels.ts";

type SpeechHost = Pick<CanvasHost, "doc" | "surface" | "options" | "model" | "shownDeck" | "selectedTable" | "translate" | "el">;

/** What the person knows of the canvas. */
interface Heard {
  readonly deck: Deck;
  readonly model: CanvasModel;
}

/** How long the words wait for the focus, which a menu gives back, in ms. */
const SETTLE = 50;
/** How much of a text a message reads, in characters. The element itself has all of it. */
const SHORT = 60;
/** How much of it the name of an item shows. */
const BRIEF = 20;
const DEGREE = 60000;

const oneLine = (text: string) => text.replace(/\s+/g, " ").trim();
const shorten = (text: string, limit = SHORT) => (text.length > limit ? `${text.slice(0, limit)}…` : text);
const joined = (...words: (string | false | undefined)[]) => words.filter(Boolean).join("、");
const bodyText = (body: TextBody) =>
  oneLine(
    body.paragraphs.map((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : " ")).join("")).join(" "),
  );
const cm = (emu: number) => `${(emu / EMU_PER_CM).toFixed(1)}cm`;

function kindOf(element: SlideElement): string {
  switch (element.type) {
    case "shape":
      return isLineGeometry(element.geometry) ? "線" : element.textBox ? "テキスト" : "図形";
    case "image":
      return "画像";
    case "table":
      return "表";
    case "group":
      return "グループ";
    case "custom":
      return "独自要素";
  }
}

/** What an element holds. The alternative text comes first, which someone wrote for this. */
function contentOf(element: SlideElement): string {
  const described = oneLine(element.description);
  if (described) return described;
  switch (element.type) {
    case "shape":
      return (element.text && bodyText(element.text)) || (element.placeholder ? placeholderPrompt(element.placeholder.kind) : "");
    case "table":
      return `${element.rows.length}行${element.columns.length}列`;
    case "group":
      return `中に${element.children.length}個`;
    case "custom":
      return joined(...Object.values(element.textSlots ?? {}).map(bodyText));
    case "image":
      return "";
  }
}

const placeOf = (index: number, count: number) => `${index + 1}個目、全部で${count}個`;

export class CanvasSpeech {
  /** The one live region. The host shows the status line, which this region reads too. */
  readonly element: HTMLElement;
  readonly #h: SpeechHost;
  readonly #listeners = new AbortController();
  /** The content of the elements, so that typing in one of them does not read the text of all. */
  readonly #contents = new WeakMap<SlideElement, string>();
  #heard: Heard | undefined;
  /** What the canvas said in the status line since. */
  #notes: string[] = [];
  /** The last command that changed the document, for a change that nothing else tells of. */
  #command: string | undefined;
  #step: "undo" | "redo" | undefined;
  /** A key, a button or a finger is down, so more of the same can follow. */
  #held = false;
  #timer: ReturnType<typeof setTimeout> | undefined;

  constructor(host: SpeechHost) {
    this.#h = host;
    this.element = host.el("div", "pg-spoken");
    this.element.setAttribute("role", "status");
    const { doc, surface } = host;
    const options = { capture: true, passive: true, signal: this.#listeners.signal };
    const press = () => {
      this.#held = true;
      // The next message can have the same words.
      this.element.textContent = "";
    };
    const release = () => {
      this.#held = false;
      this.#wait();
    };
    for (const type of ["keydown", "pointerdown"]) doc.addEventListener(type, press, options);
    for (const type of ["keyup", "pointerup", "pointercancel"]) doc.addEventListener(type, release, options);
    doc.defaultView!.addEventListener("blur", release, { signal: this.#listeners.signal });
    surface.addEventListener("focusin", () => this.#wait(), options);
  }

  dispose(): void {
    this.#listeners.abort();
    clearTimeout(this.#timer);
  }

  /** The canvas shows another state or another document. */
  changed(): void {
    if (this.#heard?.model !== this.#h.model || this.#heard.deck !== this.#h.shownDeck()) this.#wait();
  }

  /** A command changed the document. Its name, in the words of the person, tells of a change that is not of the place or the size. */
  did(command: string): void {
    this.#command = command;
  }

  stepped(kind: "undo" | "redo"): void {
    this.#step = kind;
  }

  /** What the canvas says in the status line, in the words of the person. */
  tell(text: string): void {
    if (!text) return;
    this.#notes.push(text);
    this.#wait();
  }

  /** Names the elements of the drawn slide in the order they are drawn. */
  name(slide: HTMLElement, deck: Deck): void {
    const { visible, parents } = slideElements(deck, shownSurface(this.#h.model, deck));
    const places = new Map<string | undefined, string[]>();
    for (const id of visible.keys()) {
      const parent = parents.get(id);
      places.set(parent, [...(places.get(parent) ?? []), id]);
    }
    const taken = this.#h.model.mode;
    for (const node of slide.querySelectorAll<HTMLElement>(".cx-element")) {
      const id = node.dataset.elementId!;
      const element = visible.get(id);
      if (!element) continue;
      const beside = places.get(parents.get(id))!;
      const inside = "elementId" in taken && taken.elementId === id;
      const { kind, content } = this.#name(element);
      // An image has no content of its own for a screen reader, so its name says all.
      setAttribute(node, "role", inside || element.type === "table" || element.type === "group" ? "group" : "img");
      setAttribute(node, "aria-label", this.#h.translate(joined(kind, content, placeOf(beside.indexOf(id), beside.length))));
    }
  }

  /** The kind of an element beside the selected ones and what it holds, or else its place, short enough for a list. */
  describe(id: string): string {
    const deck = this.#h.shownDeck();
    const { kind, content } = this.#name(this.#visible(deck).get(id)!);
    return joined(kind, shorten(content, BRIEF) || `${siblingIds(this.#h.model, deck).indexOf(id) + 1}個目`);
  }

  #name(element: SlideElement): { kind: string; content: string } {
    let content = this.#contents.get(element);
    if (content === undefined) {
      content = contentOf(element);
      this.#contents.set(element, content);
    }
    const { kind = kindOf(element), content: told } = this.#h.options.describeElement?.(element) ?? {};
    return { kind, content: (!element.description && told) || content };
  }

  #wait(): void {
    clearTimeout(this.#timer);
    this.#timer = setTimeout(() => this.#say(), SETTLE);
  }

  #say(): void {
    const { doc, surface } = this.#h;
    if (this.#held) return;
    const command = { name: this.#command, step: this.#step };
    this.#command = undefined;
    this.#step = undefined;
    // Elsewhere the control that has the focus tells what it did, and the state waits until the person comes back.
    const words = surface.contains(doc.activeElement) ? this.#words(command) : [];
    const notes = this.#notes.splice(0);
    if (words.length + notes.length) this.element.textContent = [...words, ...notes].join("。");
  }

  /** What is different from what the person knows. */
  #words(command: { name: string | undefined; step: "undo" | "redo" | undefined }): string[] {
    const { model } = this.#h;
    const deck = this.#h.shownDeck();
    const before = this.#heard;
    this.#heard = { deck, model };
    const words: string[] = [];
    if (command.step) words.push(command.step === "undo" ? "元に戻しました" : "やり直しました");
    const turned = before?.model.slideId !== model.slideId;
    if (turned) words.push(this.#slide(deck));

    const { ids } = model.elements;
    const { elements, cells, mode } = before?.model ?? {};
    const known = sameIds(ids, elements?.ids ?? []) && model.cells?.anchor === cells?.anchor && model.cells?.focus === cells?.focus;
    // What a mode worked on is what the person comes back to.
    const back = model.mode.kind === "select" && mode?.kind !== "select";
    if (ids.length && (!known || back)) words.push(this.#selected(deck));
    else if (!known && !turned && !command.step && model.mode.kind === "select")
      words.push(elements!.ids.some((id) => this.#visible(deck).has(id)) ? "何も選んでいません" : "削除しました");

    const editing = model.mode.kind === "text";
    const edited = mode?.kind === "text";
    if (editing && !edited) words.push("文字を編集中");
    // Text makes its box higher while the person types.
    if (before && before.deck !== deck && ids.length && !editing && !edited) words.push(...this.#moved(before.deck, deck));
    if (!words.length && command.name) words.push(command.name);
    return words;
  }

  #visible(deck: Deck): ReadonlyMap<string, SlideElement> {
    return slideElements(deck, shownSurface(this.#h.model, deck)).visible;
  }

  #slide(deck: Deck): string {
    const surface = shownSurface(this.#h.model, deck);
    if (!surface) return "スライドがありません";
    if (!isSlide(surface)) return "masterId" in surface ? joined("レイアウト", surface.name) : "マスター";
    const title = surface.elements.find(({ role }) => role === "title");
    return joined(
      `スライド${deck.slides.indexOf(surface) + 1}`,
      title && shorten(contentOf(title)),
      `全部で${deck.slides.length}枚`,
      `中に${surface.elements.length}個`,
    );
  }

  #selected(deck: Deck): string {
    const { model } = this.#h;
    const cells = this.#h.selectedTable();
    if (cells) return cellWords(cells);
    const { ids } = model.elements;
    const beside = siblingIds(model, deck);
    if (ids.length > 1) return `${ids.length}個を選びました、全部で${beside.length}個`;
    const { kind, content } = this.#name(this.#visible(deck).get(ids[0]!)!);
    return joined(kind, shorten(content), placeOf(beside.indexOf(ids[0]!), beside.length));
  }

  /** Where the selection is now, how large it is and how far it is turned, each only when it changed. */
  #moved(before: Deck, deck: Deck): string[] {
    const { model } = this.#h;
    const { ids } = model.elements;
    const frame = (at: Deck): Frame | undefined =>
      ids.every((id) => this.#visible(at).has(id)) ? selectionFrame(slideSpace(at, ids).deck, ids) : undefined;
    const from = frame(before);
    const to = frame(deck)!;
    if (!from) return [];
    const words = [];
    if (from.x !== to.x || from.y !== to.y) words.push(joined(`左から${cm(to.x)}`, `上から${cm(to.y)}`));
    if (from.cx !== to.cx || from.cy !== to.cy) words.push(joined(`幅${cm(to.cx)}`, `高さ${cm(to.cy)}`));
    if (from.rot !== to.rot) words.push(`回転${Number((to.rot / DEGREE).toFixed(1))}°`);
    const beside = siblingIds(model, deck);
    const index = beside.indexOf(ids[0]!);
    if (!words.length && siblingIds(model, before).indexOf(ids[0]!) !== index) words.push(placeOf(index, beside.length));
    return words;
  }
}

function setAttribute(node: HTMLElement, name: string, value: string): void {
  if (node.getAttribute(name) !== value) node.setAttribute(name, value);
}

function cellWords({ table, range }: NonNullable<ReturnType<SpeechHost["selectedTable"]>>): string {
  const { row, column, rowSpan, columnSpan } = range;
  const cells = table.cells.filter(
    (cell) => cell.row >= row && cell.column >= column && cell.row < row + rowSpan && cell.column < column + columnSpan,
  );
  if (cells.length === 1) return joined(`${row + 1}行目`, `${column + 1}列目`, shorten(bodyText(cells[0]!.text)) || "空");
  return joined(`${rowSpan}行${columnSpan}列を選びました`, `${row + 1}行目`, `${column + 1}列目から`);
}

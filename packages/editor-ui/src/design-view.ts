// What the editor shows in place of the parts for slides while a person edits a master or a layout: the list, the bar that
// leads back, and how many slides a change reaches.
import type { SlideCanvas } from "@ptica/canvas";
import type { Deck } from "@ptica/core/app-api";
import { followingSlides } from "@ptica/core/engine";
import { type Design, type DesignCommands, isLayout } from "./design-commands.ts";
import type { DesignList } from "./design-list.ts";
import { type EditorShell, setText } from "./editor-shell.ts";
import type { WayBack } from "./way-back.ts";

interface DesignViewHost {
  readonly canvas: SlideCanvas;
  readonly commands: DesignCommands;
  readonly list: DesignList;
  readonly shell: EditorShell;
  readonly wayBack: WayBack;
  /** Whether something else, such as a comparison, takes the place of the canvas, and the bar with it. */
  covered(): boolean;
  /** The parts for slides go, or come back. */
  toggled(): void;
}

export class DesignView {
  /** How many slides a change reaches, for the status bar. */
  readonly effect: HTMLElement;
  readonly #host: DesignViewHost;
  /** The effect in two parts, since the status bar can have room only for the count. */
  readonly #before: HTMLElement;
  readonly #count: HTMLElement;
  readonly #title: HTMLElement;
  readonly #name: HTMLElement;
  #showing = false;
  /** What the effect was counted for, since the canvas asks for it at each step of a drag. */
  #counted: { readonly deck: Deck; readonly key: string } | undefined;

  constructor(host: DesignViewHost) {
    this.#host = host;
    const doc = host.shell.workspace.ownerDocument;
    const span = (className: string) => {
      const node = doc.createElement("span");
      node.className = className;
      return node;
    };
    this.effect = span("pg-design-effect");
    this.effect.hidden = true;
    this.#before = span("");
    this.#count = span("");
    this.effect.append(this.#before, this.#count);
    this.#title = doc.createElement("h3");
    this.#title.textContent = "マスター編集";
    this.#name = span("pg-design-title");
  }

  /** Whether a master or a layout shows in the place of the slides. */
  get showing(): boolean {
    return this.#showing;
  }

  /** The canvas shows something else, or a comparison took its place. `changed` says that the document may be another one. */
  update(deck: Deck, changed: boolean): void {
    const { commands, list } = this.#host;
    const design = this.#host.covered() ? undefined : commands.shown;
    if (this.#showing !== (design !== undefined)) this.#toggle(design !== undefined);
    if (!design) return;
    setText(this.#name, design.name);
    this.#describe(design);
    list.update(deck, changed);
  }

  #toggle(on: boolean): void {
    const { canvas, list, shell, wayBack } = this.#host;
    this.#showing = on;
    this.#counted = undefined;
    const { activeElement } = this.effect.ownerDocument;
    list.element.hidden = !on;
    this.effect.hidden = !on;
    shell.showDesign(on, this.#host.covered());
    if (on) {
      wayBack.open("マスター編集", () => {
        canvas.closeDesign();
        canvas.focus();
      });
      wayBack.show([this.#title, this.#name]);
    } else {
      list.clear();
      // The comparison that covers the canvas has the bar now.
      if (!this.#host.covered()) wayBack.close();
    }
    this.#host.toggled();
    if (activeElement?.closest("[hidden]") || !activeElement?.isConnected) canvas.focus();
  }

  #describe(design: Design): void {
    const { canvas, shell } = this.#host;
    const { deck } = canvas.editor;
    const { selection } = canvas.state;
    const key = [design.id, ...selection].join();
    if (this.#counted?.deck === deck && this.#counted.key === key) return;
    this.#counted = { deck, key };
    const kind = isLayout(design) ? "レイアウト" : "マスター";
    const peers = isLayout(design)
      ? (deck.masterLayouts ?? []).filter(({ masterId }) => masterId === design.masterId)
      : (deck.masters ?? []);
    setText(shell.position, `${kind} ${peers.findIndex(({ id }) => id === design.id) + 1} / ${peers.length}`);
    const all = followingSlides(deck, design.id).length;
    const reached = selection.length ? followingSlides(deck, design.id, selection).length : all;
    const [before, count] = !all
      ? [`この${kind}の`, "スライドはない"]
      : !reached
        ? [`ここで変えても、この${kind}の`, `${all}枚は変わらない`]
        : [`ここで変えると、この${kind}の${reached < all ? `${all}枚のうち` : ""}`, `${reached}枚が変わる`];
    setText(this.#before, before);
    setText(this.#count, count);
    this.effect.title = `${before}${count}`;
  }
}

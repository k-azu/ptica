import { type Color, type PaintEdit, resolveColor, type Theme, themePalette } from "@ptica/core/app-api";
import { applyColorEdit, withColorAlpha } from "@ptica/core/engine";

import { PropertyEditSession } from "./property-edit.ts";
import { OPAQUE } from "./units.ts";

const selected = new WeakMap<HTMLInputElement, Color>();
/** 色見本の表示を更新させるイベント。文書の変更には使わない。 */
export const COLOR_DISPLAY_EVENT = "ptica-color-display";
const storageKey = "ptica.recent-colors";
export const THEME_COLOR_LABELS: Record<keyof Theme["colors"], string> = {
  dk1: "濃色 1",
  lt1: "淡色 1",
  dk2: "濃色 2",
  lt2: "淡色 2",
  accent1: "アクセント 1",
  accent2: "アクセント 2",
  accent3: "アクセント 3",
  accent4: "アクセント 4",
  accent5: "アクセント 5",
  accent6: "アクセント 6",
  hlink: "ハイパーリンク",
  folHlink: "表示済みリンク",
};
const hex = resolveColor;
const key = (color: Color) => JSON.stringify([color.kind, color.value, color.transforms ?? []]);
const toneName = (color: Color) => {
  const mod = color.transforms?.find((t) => t.kind === "lumMod")?.value;
  const off = color.transforms?.find((t) => t.kind === "lumOff")?.value;
  return off ? `・明るさ +${off / 1000}%` : mod !== undefined ? `・明るさ −${(100000 - mod) / 1000}%` : "";
};
const validTransforms = (value: unknown): boolean =>
  value === undefined ||
  (Array.isArray(value) &&
    value.length <= 64 &&
    value.every(
      (t) =>
        t &&
        ["tint", "shade", "lum", "lumMod", "lumOff", "sat", "satMod", "satOff"].includes(t.kind) &&
        Number.isInteger(t.value) &&
        t.value >= -2147483648 &&
        t.value <= 2147483647,
    ));

const showAlpha = (input: HTMLInputElement, alpha: number): void => {
  input.dataset.colorAlpha = String(alpha);
  input.style.setProperty("--pg-color-alpha", String(alpha / OPAQUE));
  input.dispatchEvent(new input.ownerDocument.defaultView!.Event(COLOR_DISPLAY_EVENT));
};

/** この色の入力のパネルに不透明度の欄を出し、色見本に今の値を示す。 */
export function enableColorAlpha(input: HTMLInputElement, color?: Color): void {
  if (color) selected.set(input, color);
  showAlpha(input, color?.alpha ?? OPAQUE);
}

/** 色の表示値を読む。部分変更の判定にはイベントの colorEdit を使う。 */
export function colorValue(input: HTMLInputElement, previous?: Color, theme?: Theme): Color {
  const choice = selected.get(input);
  const alpha = input.dataset.colorAlpha === undefined ? previous?.alpha : Number(input.dataset.colorAlpha);
  if (choice) return withColorAlpha(choice, alpha);
  if (previous && theme && hex(previous, theme).toLowerCase() === input.value.slice(1).toLowerCase()) return previous;
  return withColorAlpha({ kind: "rgb", value: input.value.slice(1).toUpperCase() }, alpha);
}

/** 今回のイベントが表す変更。ネイティブのcolor入力も同じ型へ変換する。 */
export function colorEdit(event: Event | undefined, input: HTMLInputElement): PaintEdit | undefined {
  if (event?.target !== input) return undefined;
  if (event instanceof input.ownerDocument.defaultView!.CustomEvent) return event.detail as PaintEdit;
  return { kind: "color", color: { kind: "rgb", value: input.value.slice(1).toUpperCase() } };
}

/** 複数の対象で色が揃っていないことを色見本に示す。 */
export function markColorMixed(input: HTMLInputElement): void {
  input.dataset.mixed = "true";
  input.dispatchEvent(new input.ownerDocument.defaultView!.Event(COLOR_DISPLAY_EVENT));
}

interface ColorPickerOptions {
  /** 不透明度の変更を同じ key で実行する。パネルを開いている間の変更を1回のUndoにまとめるために使う。 */
  mergeEdits?(key: string, run: () => void): void;
  /** What the colors are chosen for, such as the selected elements. The picker closes once it is something else. */
  subject?(): string;
  /** Takes the focus from the picker when the person closes it, in place of what opened it. Returns whether it did. */
  takeFocus?(opener: HTMLElement): boolean;
}

/** The control that opens the picker for a field that does not show itself, and where the picker of a size goes. */
interface ColorPickerOpener {
  readonly control: HTMLElement;
  place(size: { readonly width: number; readonly height: number }): { left: number; top: number };
}

/**
 * Chooses a color for the color fields in root: from the theme, the last ones or any other, and its opacity. It stays open
 * after a choice, until Escape or a press outside.
 */
export class ColorPicker {
  readonly #root: HTMLElement;
  readonly #theme: () => Theme;
  #panel: HTMLElement | undefined;
  #target: HTMLInputElement | undefined;
  #opener: ColorPickerOpener | undefined;
  #choosing = false;
  #recent: Color[] = [];
  /** Holds the redraw of the panel back while the opacity is dragged. */
  #dragging: PropertyEditSession | undefined;
  /** Shows the parts of the picker that depend on the color of the field. */
  #show: (() => void) | undefined;
  #subject: string | undefined;
  readonly #options: ColorPickerOptions;
  constructor(root: HTMLElement, theme: () => Theme, options: ColorPickerOptions = {}) {
    this.#root = root;
    this.#options = options;
    root.dataset.colorPickerRoot = "true";
    this.#theme = theme;
    try {
      const stored: unknown = JSON.parse(root.ownerDocument.defaultView!.localStorage.getItem(storageKey) ?? "[]");
      if (Array.isArray(stored))
        this.#recent = stored
          .filter(
            (c) =>
              c &&
              typeof c === "object" &&
              validTransforms(c.transforms) &&
              ((c.kind === "rgb" && typeof c.value === "string" && /^[0-9A-F]{6}$/u.test(c.value)) ||
                (c.kind === "theme" && Object.hasOwn(THEME_COLOR_LABELS, c.value))),
          )
          .slice(0, 12)
          .map((c) => ({ kind: c.kind, value: c.value, ...(c.transforms?.length ? { transforms: c.transforms } : {}) }) as Color);
    } catch {
      /* 保存領域を使えないホストでは画面を開いている間だけ保持する。 */
    }
    root.addEventListener("click", this.#click);
    root.addEventListener("keydown", this.#key);
    root.addEventListener("input", this.#input, true);
    root.addEventListener("change", this.#input, true);
    root.addEventListener(COLOR_DISPLAY_EVENT, this.#shown, true);
    root.ownerDocument.addEventListener("pointerdown", this.#outside, true);
    root.ownerDocument.addEventListener("scroll", this.#scroll, true);
    root.ownerDocument.defaultView?.addEventListener("resize", this.#scroll);
  }
  #isColor(target: EventTarget | null): target is HTMLInputElement {
    return (
      target instanceof this.#root.ownerDocument.defaultView!.HTMLInputElement &&
      target.type === "color" &&
      target.closest("[data-color-picker-root]") === this.#root &&
      !this.#panel?.contains(target)
    );
  }
  #click = (event: MouseEvent): void => {
    if (!this.#isColor(event.target)) return;
    event.preventDefault();
    if (event.target === this.#target) this.close(true);
    else this.open(event.target);
  };
  #key = (event: KeyboardEvent): void => {
    if (event.key === "Escape" && this.#panel) {
      event.preventDefault();
      event.stopPropagation();
      this.close(true);
    } else if (this.#isColor(event.target) && ["Enter", " ", "ArrowDown"].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      this.open(event.target);
    }
  };
  #input = (event: Event): void => {
    if (this.#choosing || !this.#isColor(event.target)) return;
    const color: Color = { kind: "rgb", value: event.target.value.slice(1).toUpperCase() };
    selected.set(event.target, color);
    delete event.target.dataset.empty;
    if (event.type === "change") this.#remember(color);
  };
  #shown = (event: Event): void => {
    if (event.target === this.#target) this.#show?.();
  };
  #outside = (event: PointerEvent): void => {
    if (!this.#control?.contains(event.target as Node) && !this.#panel?.contains(event.target as Node)) this.close();
  };
  /** What opened the picker, which gets the focus back. */
  get #control(): HTMLElement | undefined {
    return this.#opener?.control ?? this.#target;
  }
  #scroll = (event: Event): void => {
    if (!(event.target instanceof this.#root.ownerDocument.defaultView!.Node) || !this.#panel?.contains(event.target)) this.#position();
  };
  #position(): void {
    if (!this.#panel || !this.#target) return;
    if (!this.#target.isConnected) {
      this.close();
      return;
    }
    const view = this.#root.ownerDocument.defaultView!,
      bounds = this.#target.getBoundingClientRect(),
      box = this.#panel.getBoundingClientRect();
    const { left, top } = this.#opener?.place(box) ?? { left: bounds.left, top: bounds.bottom + 4 };
    this.#panel.style.left = `${Math.max(8, Math.min(left, view.innerWidth - box.width - 8))}px`;
    this.#panel.style.top = `${Math.max(8, Math.min(top, view.innerHeight - box.height - 8))}px`;
  }
  #remember(color: Color): void {
    this.#recent = [color, ...this.#recent.filter((c) => key(c) !== key(color))].slice(0, 12);
    try {
      this.#root.ownerDocument.defaultView!.localStorage.setItem(storageKey, JSON.stringify(this.#recent));
    } catch {
      /* 履歴の保存失敗で書式変更を妨げない。 */
    }
  }
  /** The field that the picker is open for. */
  get target(): HTMLInputElement | undefined {
    return this.#target;
  }
  /** Goes on with the field that took the place of its own, as after the panel was drawn again, or closes without one. */
  follow(target: HTMLInputElement | undefined): void {
    if (!this.#panel || target === this.#target) return;
    if (!target) {
      this.close();
      return;
    }
    this.#target = target;
    this.#setExpanded(true);
    this.#show?.();
  }
  #setExpanded(expanded: boolean): void {
    this.#control?.setAttribute("aria-expanded", String(expanded));
    if (expanded) this.#control?.setAttribute("aria-haspopup", "dialog");
  }
  open(target: HTMLInputElement, opener?: ColorPickerOpener): void {
    this.close();
    const doc = this.#root.ownerDocument,
      theme = this.#theme();
    const panel = doc.createElement("div");
    panel.className = "pg-color-picker";
    panel.setAttribute("role", "dialog");
    panel.setAttribute("aria-label", `${target.getAttribute("aria-label") ?? "色"}の選択`);
    panel.addEventListener("keydown", (event) => {
      // Undo and the like go on to the editor.
      if (!event.ctrlKey && !event.metaKey) event.stopPropagation();
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        this.close(true);
      }
      if (event.key === "Tab") {
        const fields = [...panel.querySelectorAll<HTMLElement>("button, input")];
        const current = fields.indexOf(doc.activeElement as HTMLElement);
        if ((event.shiftKey && current === 0) || (!event.shiftKey && current === fields.length - 1)) {
          event.preventDefault();
          fields[event.shiftKey ? fields.length - 1 : 0]?.focus();
        }
      }
    });
    this.#target = target;
    this.#opener = opener;
    this.#panel = panel;
    this.#subject = this.#options.subject?.();
    this.#setExpanded(true);
    const shows: (() => void)[] = [];
    this.#show = () => {
      for (const show of shows) show();
    };
    /** The field, unless it is gone. Then the picker closes. */
    const field = () => {
      if (this.#target?.isConnected) return this.#target;
      this.close();
      return undefined;
    };
    const choose = (color: Color) => {
      const input = field();
      if (!input) return;
      this.#remember(color);
      selected.set(input, applyColorEdit(colorValue(input), { kind: "color", color }));
      input.value = `#${hex(color, theme)}`;
      delete input.dataset.empty;
      this.#notify(input, { kind: "color", color });
      this.#show?.();
    };
    // data-color-none を持つ入力では「色なし」も選べる。選んだ結果は data-empty で受け取る。
    if (target.dataset.colorNone) {
      const none = doc.createElement("button");
      none.type = "button";
      none.className = "pg-color-none";
      none.textContent = target.dataset.colorNone;
      shows.push(() => none.setAttribute("aria-pressed", String(this.#target?.dataset.empty === "true")));
      none.onclick = () => {
        const input = field();
        if (!input) return;
        input.dataset.empty = "true";
        this.#notify(input, { kind: "none" });
        this.#show?.();
      };
      panel.append(none);
    }
    const group = (title: string, colors: Color[], columns = 6) => {
      const heading = doc.createElement("h3");
      heading.textContent = title;
      const grid = doc.createElement("div");
      grid.className = "pg-color-swatches";
      grid.style.gridTemplateColumns = `repeat(${columns}, minmax(0, 1fr))`;
      for (const color of colors) {
        const value = hex(color, theme),
          name = color.kind === "theme" ? THEME_COLOR_LABELS[color.value] + toneName(color) : `#${value}`;
        const button = doc.createElement("button");
        button.type = "button";
        button.title = `${name} · #${value}`;
        button.setAttribute("aria-label", `${title} ${name}`);
        button.style.backgroundColor = `#${value}`;
        button.onclick = () => choose(color);
        grid.append(button);
      }
      if (!colors.length) {
        const note = doc.createElement("p");
        note.textContent = "まだありません";
        grid.append(note);
      }
      panel.append(heading, grid);
    };
    // 並びと濃淡は Core の themePalette（LLM の read_deck と共通）に従う。基本色の行の下に濃淡を1段ずつ並べる。
    const palette = themePalette(theme).filter((entry) => entry.variants.length);
    const colors: Color[] = [
      ...palette.map((entry) => entry.base.color),
      ...[0, 1, 2, 3, 4].flatMap((row) => palette.map((entry) => entry.variants[row]!.color)),
    ];
    group("テーマ色", colors, 10);
    group("リンク色", [
      { kind: "theme", value: "hlink" },
      { kind: "theme", value: "folHlink" },
    ]);
    group("最近使った色", this.#recent);
    const label = doc.createElement("label");
    label.textContent = "その他の色";
    const custom = doc.createElement("input");
    custom.type = "color";
    custom.value = target.value;
    custom.setAttribute("aria-label", "その他の色");
    custom.addEventListener("change", () => choose({ kind: "rgb", value: custom.value.slice(1).toUpperCase() }));
    label.append(custom);
    panel.append(label);
    if (target.dataset.colorAlpha !== undefined) {
      const { row, show } = this.#alphaRow(field);
      shows.push(show);
      panel.append(row);
    }
    this.#show();
    // Inside an open popover the picker lies above it, and a press in the picker is not one outside of the popover.
    (target.closest("[popover]") ?? this.#root).append(panel);
    this.#position();
    panel.querySelector("button")?.focus({ preventScroll: true });
  }
  /** The fields of the opacity. Every change of it while the picker is open is one step of undo. */
  #alphaRow(field: () => HTMLInputElement | undefined): { row: HTMLElement; show: () => void } {
    const doc = this.#root.ownerDocument,
      mergeKey = `opacity-${crypto.randomUUID()}`;
    const row = doc.createElement("div");
    row.className = "pg-color-alpha";
    const title = doc.createElement("span");
    title.textContent = "不透明度";
    const range = doc.createElement("input");
    range.type = "range";
    range.min = "0";
    range.max = "100";
    range.step = "1";
    range.setAttribute("aria-label", "不透明度");
    const number = doc.createElement("input");
    number.type = "number";
    number.min = "0";
    number.max = "100";
    number.step = "any";
    number.setAttribute("aria-label", "不透明度(%)");
    // The style sheet fills the track up to here.
    const fill = () => range.style.setProperty("--pg-range", `${range.value}%`);
    const show = () => {
      if (!this.#target || this.#dragging || doc.activeElement === number) return;
      range.value = number.value = String(Number(this.#target.dataset.colorAlpha) / 1000);
      // Without a color there is nothing to see through.
      range.disabled = number.disabled = this.#target.dataset.empty === "true";
      fill();
    };
    const commit = (value: number) => {
      fill();
      const target = field();
      if (!target) return;
      const alpha = Math.round(value * 1000);
      selected.set(target, applyColorEdit(colorValue(target), { kind: "alpha", alpha }));
      showAlpha(target, alpha);
      const notify = () => this.#notify(target, { kind: "alpha", alpha });
      if (this.#options.mergeEdits) this.#options.mergeEdits(mergeKey, notify);
      else notify();
    };
    range.addEventListener("input", () => {
      number.value = range.value;
      if (this.#target) this.#dragging ??= new PropertyEditSession(this.#target);
      commit(Number(range.value));
    });
    range.addEventListener("change", () => this.#endDrag());
    number.addEventListener("change", () => {
      const value = Number(number.value);
      if (!number.value.trim() || !Number.isFinite(value)) {
        number.value = range.value;
        return;
      }
      const clamped = Math.max(0, Math.min(100, value));
      number.value = range.value = String(clamped);
      commit(clamped);
    });
    row.append(title, range, number);
    return { row, show };
  }
  #endDrag(): void {
    this.#dragging?.end();
    this.#dragging = undefined;
  }
  #notify(target: HTMLInputElement, edit: PaintEdit): void {
    const doc = this.#root.ownerDocument,
      view = doc.defaultView!,
      active = doc.activeElement;
    this.#choosing = true;
    try {
      target.dispatchEvent(new view.CustomEvent("input", { bubbles: true, detail: edit }));
      target.dispatchEvent(new view.CustomEvent("change", { bubbles: true, detail: edit }));
    } finally {
      this.#choosing = false;
    }
    // Text that is edited takes the focus each time it is drawn.
    if (this.#panel?.contains(active) && doc.activeElement !== active) (active as HTMLElement).focus({ preventScroll: true });
  }
  /** The view changed. The picker stays open through a change of the document, such as one that others made. */
  update(): void {
    if (this.#panel && this.#subject !== this.#options.subject?.()) this.close();
  }
  close(focus = false): void {
    const control = this.#control;
    this.#panel?.remove();
    this.#panel = this.#show = undefined;
    this.#setExpanded(false);
    if (focus && control?.isConnected && !this.#options.takeFocus?.(control)) control.focus({ preventScroll: true });
    this.#target = this.#opener = undefined;
    this.#endDrag();
  }
  dispose(): void {
    this.close();
    delete this.#root.dataset.colorPickerRoot;
    this.#root.removeEventListener("click", this.#click);
    this.#root.removeEventListener("keydown", this.#key);
    this.#root.removeEventListener("input", this.#input, true);
    this.#root.removeEventListener("change", this.#input, true);
    this.#root.removeEventListener(COLOR_DISPLAY_EVENT, this.#shown, true);
    this.#root.ownerDocument.removeEventListener("pointerdown", this.#outside, true);
    this.#root.ownerDocument.removeEventListener("scroll", this.#scroll, true);
    this.#root.ownerDocument.defaultView?.removeEventListener("resize", this.#scroll);
  }
}

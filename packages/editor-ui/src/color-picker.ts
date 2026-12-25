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
}

/** 既存のcolor入力に、共通のテーマ色・履歴・任意色の選択を接続する。 */
export class ColorPicker {
  readonly #root: HTMLElement;
  readonly #theme: () => Theme;
  #panel: HTMLElement | undefined;
  #target: HTMLInputElement | undefined;
  #choosing = false;
  #recent: Color[] = [];
  #session: PropertyEditSession | undefined;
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
    this.open(event.target);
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
  #outside = (event: PointerEvent): void => {
    if (event.target !== this.#target && !this.#panel?.contains(event.target as Node)) this.close();
  };
  #scroll = (event: Event): void => {
    if (!(event.target instanceof this.#root.ownerDocument.defaultView!.Node) || !this.#panel?.contains(event.target)) this.#position();
  };
  #position(): void {
    if (!this.#panel || !this.#target) return;
    if (!this.#target.isConnected) {
      this.close();
      return;
    }
    const doc = this.#root.ownerDocument,
      bounds = this.#target.getBoundingClientRect(),
      box = this.#panel.getBoundingClientRect();
    this.#panel.style.left = `${Math.max(8, Math.min(bounds.left, doc.defaultView!.innerWidth - box.width - 8))}px`;
    this.#panel.style.top = `${Math.max(8, Math.min(bounds.bottom + 4, doc.defaultView!.innerHeight - box.height - 8))}px`;
  }
  #remember(color: Color): void {
    this.#recent = [color, ...this.#recent.filter((c) => key(c) !== key(color))].slice(0, 12);
    try {
      this.#root.ownerDocument.defaultView!.localStorage.setItem(storageKey, JSON.stringify(this.#recent));
    } catch {
      /* 履歴の保存失敗で書式変更を妨げない。 */
    }
  }
  open(target: HTMLInputElement): void {
    this.close();
    const doc = this.#root.ownerDocument,
      theme = this.#theme();
    const panel = doc.createElement("div");
    panel.className = "pg-color-picker";
    panel.setAttribute("role", "dialog");
    panel.setAttribute("aria-label", `${target.getAttribute("aria-label") ?? "色"}の選択`);
    panel.addEventListener("keydown", (event) => {
      event.stopPropagation();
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
    this.#panel = panel;
    this.#subject = this.#options.subject?.();
    const session = new PropertyEditSession(target);
    this.#session = session;
    target.setAttribute("aria-expanded", "true");
    target.setAttribute("aria-haspopup", "dialog");
    const choose = (color: Color) => {
      if (!target.isConnected) {
        this.close();
        return;
      }
      this.#remember(color);
      selected.set(target, applyColorEdit(colorValue(target), { kind: "color", color }));
      target.value = `#${hex(color, theme)}`;
      delete target.dataset.empty;
      this.#notify(target, { kind: "color", color });
    };
    // data-color-none を持つ入力では「色なし」も選べる。選んだ結果は data-empty で受け取る。
    if (target.dataset.colorNone) {
      const none = doc.createElement("button");
      none.type = "button";
      none.className = "pg-color-none";
      none.textContent = target.dataset.colorNone;
      none.setAttribute("aria-pressed", String(target.dataset.empty === "true"));
      none.onclick = () => {
        if (!target.isConnected) {
          this.close();
          return;
        }
        target.dataset.empty = "true";
        this.#notify(target, { kind: "none" });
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
    if (target.dataset.colorAlpha !== undefined) panel.append(this.#alphaRow(target, session));
    this.#root.append(panel);
    this.#position();
    panel.querySelector("button")?.focus({ preventScroll: true });
  }
  /** 不透明度の欄。色の選択と違い、続けて調整できるよう変更してもパネルを閉じない。 */
  #alphaRow(target: HTMLInputElement, session: PropertyEditSession): HTMLElement {
    const doc = this.#root.ownerDocument,
      view = doc.defaultView!,
      percent = String(Number(target.dataset.colorAlpha) / 1000);
    const row = doc.createElement("div");
    row.className = "pg-color-alpha";
    const title = doc.createElement("span");
    title.textContent = "不透明度";
    const range = doc.createElement("input");
    range.type = "range";
    range.min = "0";
    range.max = "100";
    range.step = "1";
    range.value = percent;
    range.setAttribute("aria-label", "不透明度");
    const number = doc.createElement("input");
    number.type = "number";
    number.min = "0";
    number.max = "100";
    number.step = "any";
    number.value = percent;
    number.setAttribute("aria-label", "不透明度(%)");
    // 色なしのときは透かす色がない。色を選ぶと開き直して調整できる。
    range.disabled = number.disabled = target.dataset.empty === "true";
    // The style sheet fills the track up to here.
    const fill = () => range.style.setProperty("--pg-range", `${range.value}%`);
    fill();
    const commit = (value: number) => {
      fill();
      if (!target.isConnected) {
        this.close();
        return;
      }
      const alpha = Math.round(value * 1000);
      selected.set(target, applyColorEdit(colorValue(target), { kind: "alpha", alpha }));
      showAlpha(target, alpha);
      const notify = () => {
        target.dispatchEvent(new view.CustomEvent("input", { bubbles: true, detail: { kind: "alpha", alpha } }));
        target.dispatchEvent(new view.CustomEvent("change", { bubbles: true, detail: { kind: "alpha", alpha } }));
      };
      this.#choosing = true;
      try {
        session.update((key) => {
          if (this.#options.mergeEdits) this.#options.mergeEdits(key, notify);
          else notify();
        });
      } finally {
        this.#choosing = false;
      }
    };
    range.addEventListener("input", () => {
      number.value = range.value;
      commit(Number(range.value));
    });
    number.addEventListener("change", () => {
      const value = Number(number.value);
      if (!number.value.trim() || !Number.isFinite(value)) {
        number.value = String(Number(target.dataset.colorAlpha) / 1000);
        return;
      }
      const clamped = Math.max(0, Math.min(100, value));
      number.value = range.value = String(clamped);
      commit(clamped);
    });
    row.append(title, range, number);
    return row;
  }
  #notify(target: HTMLInputElement, edit: PaintEdit): void {
    const view = this.#root.ownerDocument.defaultView!;
    this.close(true);
    this.#choosing = true;
    try {
      target.dispatchEvent(new view.CustomEvent("input", { bubbles: true, detail: edit }));
      target.dispatchEvent(new view.CustomEvent("change", { bubbles: true, detail: edit }));
    } finally {
      this.#choosing = false;
    }
  }
  /** The view changed. The picker stays open through a change of the document, such as one that others made. */
  update(): void {
    if (this.#panel && this.#subject !== this.#options.subject?.()) this.close();
  }
  close(focus = false): void {
    this.#panel?.remove();
    this.#panel = undefined;
    this.#target?.setAttribute("aria-expanded", "false");
    if (focus && this.#target?.isConnected) this.#target.focus({ preventScroll: true });
    this.#target = undefined;
    this.#session?.end();
    this.#session = undefined;
  }
  dispose(): void {
    this.close();
    delete this.#root.dataset.colorPickerRoot;
    this.#root.removeEventListener("click", this.#click);
    this.#root.removeEventListener("keydown", this.#key);
    this.#root.removeEventListener("input", this.#input, true);
    this.#root.removeEventListener("change", this.#input, true);
    this.#root.ownerDocument.removeEventListener("pointerdown", this.#outside, true);
    this.#root.ownerDocument.removeEventListener("scroll", this.#scroll, true);
    this.#root.ownerDocument.defaultView?.removeEventListener("resize", this.#scroll);
  }
}

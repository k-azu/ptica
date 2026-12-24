// The one popover that chooses a color or a fill, for the color fields of the panel, the bubble and the extensions.
import { type Color, type PaintEdit, resolveColor, type Theme, themePalette } from "@ptica/core/app-api";
import { applyColorEdit } from "@ptica/core/engine";
import { choiceGrid } from "./choice-grid.ts";
import {
  COLOR_DISPLAY_EVENT,
  colorKey,
  colorName,
  colorState,
  colorValue,
  holdColor,
  PAINT_KINDS,
  type PaintKind,
  paintOf,
  THEME_COLOR_LABELS,
} from "./color-field.ts";
import { fromHsv, type Hsv, toHsv } from "./color-space.ts";
import { redrawControls } from "./control-places.ts";
import { iconButton } from "./icon-controls.ts";
import { type PlacePopover, Popover } from "./popover.ts";
import { EDITOR_ROOT, followDrag, PROPERTY_EDIT_END, PropertyEditSession, propertyEditing } from "./property-edit.ts";
import { fieldProblem, PropertyFields, showFieldProblem } from "./property-fields.ts";
import { ViewChoices } from "./view-storage.ts";

const RECENT = "recent-colors";
/** One row of the popover. */
const RECENT_COUNT = 10;
const MAKER = "color-maker";
const TONES = [0, 1, 2, 3, 4];
const COLUMNS = 10;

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
const validColor = (c: unknown): c is Color => {
  const color = c as Color | null;
  return (
    !!color &&
    typeof color === "object" &&
    validTransforms(color.transforms) &&
    ((color.kind === "rgb" && /^[0-9A-F]{6}$/u.test(color.value)) ||
      (color.kind === "theme" && Object.hasOwn(THEME_COLOR_LABELS, color.value)))
  );
};

interface ColorPickerOptions {
  /** Keeps the last colors and what the person left open. */
  choices?: ViewChoices;
  /** What the colors are chosen for, such as the selected elements. The popover closes once it is something else. */
  subject?(): string;
  /** Takes the focus when the person closes the popover, in place of what opened it. Returns whether it did. */
  takeFocus?(opener: HTMLElement): boolean;
}
/** The control that opens the popover for a field that does not show itself, and where the popover goes. */
interface ColorPickerOpener {
  readonly control: HTMLElement;
  readonly place: PlacePopover;
}
type ScreenPicker = new () => { open(): Promise<{ sRGBHex: string }> };

/** One open popover. Another can open from a color field inside it, such as that of a stop of a gradient. */
class ColorWindow {
  readonly #owner: ColorPicker;
  readonly popover: Popover;
  #input: HTMLInputElement;
  /** Keeps the hue while the color is gray or black, which have none. */
  #made: { hsv: Hsv; hex: string } | undefined;
  #typing = false;
  #owed = false;
  #keys: string | undefined;

  constructor(owner: ColorPicker, input: HTMLInputElement, opener?: ColorPickerOpener) {
    this.#owner = owner;
    this.#input = input;
    this.popover = new Popover(opener?.control ?? input, {
      label: `${input.getAttribute("aria-label") ?? "色"}の選択`,
      role: "dialog",
      className: "pg-color-picker",
      place: opener?.place,
      takeFocus: owner.takeFocus,
      onFollow: (next) => {
        if (!opener && owner.isColor(next)) this.#input = next;
        this.update();
      },
      onClose: () => owner.closed(this),
    });
    const { element } = this.popover;
    element.addEventListener("input", (event) => {
      this.#typing = event.target instanceof element.ownerDocument.defaultView!.HTMLInputElement && event.target.type === "text";
    });
    element.addEventListener(
      "change",
      (event) => {
        this.#typing = false;
        const field = event.target as HTMLInputElement;
        showFieldProblem(field, fieldProblem(field));
      },
      true,
    );
    element.addEventListener("focusout", () => {
      this.#typing = false;
    });
    // Enter applies what was typed. The focus stays in the popover, which Escape then closes.
    element.addEventListener("keydown", (event) => {
      if (event.key !== "Enter" || event.isComposing || !this.#typing) return;
      const field = event.target as HTMLInputElement;
      const { fieldKey } = field.dataset;
      event.preventDefault();
      field.blur();
      (field.isConnected ? field : element.querySelector<HTMLElement>(`[data-field-key="${fieldKey}"]`))?.focus({ preventScroll: true });
    });
  }
  get input(): HTMLInputElement {
    return this.#input;
  }
  get #theme(): Theme {
    return this.#owner.theme();
  }

  open(): void {
    this.#draw();
    this.popover.position();
    const { element } = this.popover;
    (element.querySelector<HTMLElement>('[aria-checked="true"]') ?? element.querySelector<HTMLElement>("button"))?.focus({
      preventScroll: true,
    });
  }

  /** Shows what the field holds by now, unless the person drags or types here. */
  update(): void {
    if (propertyEditing(this.#owner.root) || this.#typing) {
      this.#owed = true;
      return;
    }
    this.#owed = false;
    const { element } = this.popover;
    if (!element.isConnected) return;
    const { offsetHeight } = element;
    redrawControls(element, () => this.#draw());
    if (element.offsetHeight !== offsetHeight) this.popover.position();
  }
  settle(): void {
    if (this.#owed) this.update();
  }

  /** The color that holds, or undefined without one, or when the colors of the selection differ. */
  #current(): Color | undefined {
    const { mixed, empty } = this.#input.dataset;
    return mixed === "true" || empty === "true" ? undefined : colorValue(this.#input);
  }

  #notify(edit: PaintEdit): void {
    const input = this.#input;
    const { CustomEvent } = input.ownerDocument.defaultView!;
    const active = input.ownerDocument.activeElement;
    this.#owner.choosing = true;
    try {
      input.dispatchEvent(new CustomEvent("input", { bubbles: true, detail: edit }));
      input.dispatchEvent(new CustomEvent("change", { bubbles: true, detail: edit }));
    } finally {
      this.#owner.choosing = false;
    }
    // Text that is edited takes the focus each time it is drawn.
    if (this.popover.element.contains(active)) (active as HTMLElement).focus({ preventScroll: true });
  }
  #choose(color: Color, remember = true): void {
    if (remember) this.#owner.remember(color);
    holdColor(this.#input, applyColorEdit(colorValue(this.#input), { kind: "color", color }), this.#theme);
    this.#notify({ kind: "color", color });
    if (remember) this.update();
  }

  #draw(): void {
    const { element } = this.popover;
    element.replaceChildren();
    const source = paintOf(this.#input);
    if (source) this.#drawKinds(source.kinds, source.kind, (kind) => source.choose(kind));
    if (source?.render && !["none", "solid"].includes(source.kind)) source.render(element);
    else this.#drawColors(element);
  }

  #drawKinds(kinds: readonly PaintKind[], current: PaintKind, choose: (kind: PaintKind) => void): void {
    const mixed = this.#input.dataset.mixed === "true";
    const doc = this.popover.element.ownerDocument;
    const row = choiceGrid(
      doc,
      "塗りの種類",
      kinds.length,
      kinds.map((kind) => ({
        label: PAINT_KINDS[kind],
        checked: kind === current && !mixed,
        dress: (cell) => {
          cell.textContent = PAINT_KINDS[kind];
        },
        choose: () => {
          if (kind !== current || mixed) choose(kind);
        },
      })),
    );
    row.classList.add("pg-paint-kinds");
    this.popover.element.append(row);
  }

  #samples(host: HTMLElement, title: string, colors: readonly Color[], className?: string): void {
    const doc = host.ownerDocument,
      theme = this.#theme;
    const current = this.#current();
    const held = current && colorKey(current);
    const heading = doc.createElement("h3");
    heading.textContent = title;
    const grid = choiceGrid(
      doc,
      title,
      COLUMNS,
      colors.map((color) => {
        const name = colorName(color, theme),
          hex = `#${resolveColor(color, theme)}`;
        return {
          label: `${title} ${name}`,
          checked: colorKey(color) === held,
          dress: (cell) => {
            cell.title = name === hex ? hex : `${name} · ${hex}`;
            cell.style.backgroundColor = hex;
          },
          choose: () => this.#choose(color),
        };
      }),
    );
    grid.classList.add("pg-color-samples", ...(className ? [className] : []));
    host.append(heading, grid);
  }

  #drawColors(host: HTMLElement): void {
    const theme = this.#theme;
    // The order and the shades are those of the palette of the core, which an agent reads too: the base colors, then a row for each shade.
    const palette = themePalette(theme).filter((entry) => entry.variants.length);
    const base = palette.map((entry) => entry.base.color);
    const tones = TONES.flatMap((row) => palette.map((entry) => entry.variants[row]!.color));
    this.#samples(host, "テーマの色", [...base, ...tones], "pg-theme-samples");
    if (this.#owner.recent.length) this.#samples(host, "最近使った色", this.#owner.recent);
    this.#drawMaker(host);
    this.#drawCode(host);
    if (this.#input.dataset.colorAlpha !== undefined) this.#drawAlpha(host);
  }

  #drawMaker(host: HTMLElement): void {
    const doc = host.ownerDocument;
    const open = this.#owner.makerOpen;
    const link = doc.createElement("button");
    link.type = "button";
    link.className = "pg-link pg-color-maker";
    link.textContent = "ほかの色を作る";
    link.setAttribute("aria-expanded", String(open));
    link.onclick = () => {
      this.#owner.makerOpen = !open;
      this.update();
    };
    host.append(link);
    if (!open) return;

    const hex = this.#input.value.slice(1).toUpperCase();
    const known = this.#made?.hex === hex ? this.#made.hsv : toHsv(hex);
    let hsv = known;
    const area = doc.createElement("div"),
      hue = doc.createElement("div");
    area.className = "pg-color-area";
    hue.className = "pg-color-hue";
    const slider = (node: HTMLElement, label: string) => {
      node.tabIndex = 0;
      node.setAttribute("role", "slider");
      node.setAttribute("aria-label", label);
      node.append(doc.createElement("i"));
    };
    slider(area, "鮮やかさと明るさ");
    slider(hue, "色み");
    hue.setAttribute("aria-valuemin", "0");
    hue.setAttribute("aria-valuemax", "360");
    area.setAttribute("aria-valuemin", "0");
    area.setAttribute("aria-valuemax", "100");
    const show = () => {
      area.style.setProperty("--pg-hue", `hsl(${hsv.h} 100% 50%)`);
      area.style.setProperty("--pg-x", `${hsv.s}%`);
      area.style.setProperty("--pg-y", `${100 - hsv.v}%`);
      area.setAttribute("aria-valuenow", String(Math.round(hsv.s)));
      area.setAttribute("aria-valuetext", `鮮やかさ ${Math.round(hsv.s)}%、明るさ ${Math.round(hsv.v)}%`);
      hue.style.setProperty("--pg-x", `${(hsv.h / 360) * 100}%`);
      hue.setAttribute("aria-valuenow", String(Math.round(hsv.h)));
      hue.setAttribute("aria-valuetext", `${Math.round(hsv.h)}°`);
    };
    show();
    const make = (next: Hsv) => {
      hsv = next;
      show();
      const value = fromHsv(hsv);
      this.#made = { hsv, hex: value };
      return () => this.#choose({ kind: "rgb", value }, false);
    };
    const remember = () => {
      if (this.#made) this.#owner.remember({ kind: "rgb", value: this.#made.hex });
    };
    const drags = (node: HTMLElement, at: (x: number, y: number) => Hsv, step: (dx: number, dy: number) => Hsv) => {
      node.addEventListener("pointerdown", (start) => {
        if (start.button !== 0) return;
        start.preventDefault();
        node.focus({ preventScroll: true });
        this.#keys = undefined;
        const before = hsv,
          restoreInput = colorState(this.#input);
        followDrag(node, start, {
          move: (event) => {
            const box = node.getBoundingClientRect();
            const part = (value: number, size: number) => (size ? Math.max(0, Math.min(1, value / size)) : 0);
            return make(at(part(event.clientX - box.left, box.width), part(event.clientY - box.top, box.height)));
          },
          restore: () => {
            make(before);
            this.#made = undefined;
            restoreInput();
          },
          end: () => {
            remember();
            this.#owed = true;
          },
        });
      });
      node.addEventListener("keydown", (event) => {
        const [dx, dy] = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, 1], ArrowDown: [0, -1] }[event.key] ?? [];
        if (dx === undefined || dy === undefined || event.ctrlKey || event.metaKey || event.altKey) return;
        event.preventDefault();
        const by = event.shiftKey ? 10 : 1;
        const edit = make(step(dx * by, dy * by));
        // The steps that follow each other are one step of undo.
        this.#keys ??= `color-${crypto.randomUUID()}`;
        const session = new PropertyEditSession(node, this.#keys);
        session.update(edit);
        session.end();
      });
      node.addEventListener("focusout", () => {
        if (this.#keys) remember();
        this.#keys = undefined;
      });
    };
    const limit = (value: number, max: number) => Math.max(0, Math.min(max, value));
    drags(
      area,
      (x, y) => ({ h: hsv.h, s: x * 100, v: (1 - y) * 100 }),
      (dx, dy) => ({ h: hsv.h, s: limit(hsv.s + dx, 100), v: limit(hsv.v + dy, 100) }),
    );
    drags(
      hue,
      (x) => ({ ...hsv, h: x * 360 }),
      (dx, dy) => ({ ...hsv, h: limit(hsv.h + dx + dy, 360) }),
    );
    host.append(area, hue);
  }

  #drawCode(host: HTMLElement): void {
    const doc = host.ownerDocument;
    const fields = new PropertyFields(host);
    const shown = this.#current();
    const row = fields.row("色コード", () => {
      const code = fields.input("code", "色コード", shown ? `#${resolveColor(shown, this.#theme)}` : "", "text");
      code.spellcheck = false;
      if (!shown) code.placeholder = this.#input.dataset.mixed === "true" ? "混在" : PAINT_KINDS.none;
      code.addEventListener("input", () => code.setCustomValidity(""));
      code.addEventListener("change", (event) => {
        event.stopPropagation();
        const digits = /^#?([0-9a-f]{3}|[0-9a-f]{6})$/iu.exec(code.value.normalize("NFKC").trim())?.[1]?.toUpperCase();
        code.setCustomValidity(digits ? "" : "#1A2B3C のように入力してください");
        showFieldProblem(code, fieldProblem(code));
        if (digits) this.#choose({ kind: "rgb", value: digits.length === 3 ? [...digits].map((digit) => digit + digit).join("") : digits });
      });
    });
    if (shown?.kind === "theme") {
      const note = doc.createElement("span");
      note.className = "pg-color-theme-name";
      note.textContent = colorName(shown, this.#theme);
      row.append(note);
    }
    const view = doc.defaultView as Window & { EyeDropper?: ScreenPicker };
    const Picker = view.EyeDropper;
    // Electron has the constructor, but to open it can hang or end the application, as in a webview of VS Code.
    if (!Picker || this.#owner.screenPickerFails || /\bElectron\//u.test(view.navigator.userAgent)) return;
    const pick = iconButton(doc, "画面から色を拾う", "pickColor", () => {
      new Picker().open().then(
        ({ sRGBHex }) => {
          if (this.popover.element.isConnected) this.#choose({ kind: "rgb", value: sRGBHex.slice(1).toUpperCase() });
        },
        (error: unknown) => {
          // Escape ends it without a color. Any other error means that this page cannot use it.
          if ((error as Error).name === "AbortError") return;
          this.#owner.screenPickerFails = true;
          this.update();
        },
      );
    });
    pick.classList.add("pg-outline");
    row.querySelector(".pg-row-fields")!.append(pick);
  }

  #drawAlpha(host: HTMLElement): void {
    const fields = new PropertyFields(host);
    const input = this.#input;
    const alpha = fields.bar("alpha", "不透明度(%)", Number(input.dataset.colorAlpha), {
      unit: "percent",
      min: 0,
      max: 100,
      caption: "不透明度",
    });
    // Without a color there is nothing to see through.
    if (input.dataset.empty === "true") for (const field of fields.parent.querySelectorAll("input")) field.disabled = true;
    fields.onChange((event) => {
      event.stopPropagation();
      const edit = { kind: "alpha", alpha: fields.stored("alpha") } as const;
      const { mixed } = this.#input.dataset;
      holdColor(this.#input, applyColorEdit(colorValue(this.#input), edit), this.#theme);
      if (mixed) this.#input.dataset.mixed = mixed;
      this.#notify(edit);
    });
    alpha.addEventListener("change", () => this.settle());
  }
}

/**
 * Opens the color popover for the color fields in root. It stays open after a choice, until Escape or a press outside.
 */
export class ColorPicker {
  readonly root: HTMLElement;
  readonly theme: () => Theme;
  /** The windows from the outer one to the inner one. */
  #windows: ColorWindow[] = [];
  #subject: string | undefined;
  readonly #options: ColorPickerOptions;
  readonly #choices: ViewChoices;
  recent: readonly Color[];
  choosing = false;
  /** The browser has the picker for a color of the screen, but this page cannot use it. */
  screenPickerFails = false;

  constructor(root: HTMLElement, theme: () => Theme, options: ColorPickerOptions = {}) {
    this.root = root;
    this.theme = theme;
    this.#options = options;
    this.#choices = options.choices ?? new ViewChoices();
    root.setAttribute(EDITOR_ROOT, "");
    const kept: unknown = this.#choices.read(RECENT);
    this.recent = Array.isArray(kept)
      ? kept
          .filter(validColor)
          .slice(0, RECENT_COUNT)
          .map((c) => ({ kind: c.kind, value: c.value, ...(c.transforms?.length ? { transforms: c.transforms } : {}) }) as Color)
      : [];
    root.addEventListener("click", this.#click);
    root.addEventListener("keydown", this.#key);
    root.addEventListener("input", this.#changed, true);
    root.addEventListener("change", this.#changed, true);
    root.addEventListener(COLOR_DISPLAY_EVENT, this.#shown, true);
    root.addEventListener(PROPERTY_EDIT_END, this.#settled);
  }
  isColor(target: EventTarget | null): target is HTMLInputElement {
    return (
      target instanceof this.root.ownerDocument.defaultView!.HTMLInputElement &&
      target.type === "color" &&
      target.closest(`[${EDITOR_ROOT}]`) === this.root
    );
  }
  get takeFocus() {
    return this.#options.takeFocus;
  }
  get makerOpen(): boolean {
    return this.#choices.read<{ open: boolean }>(MAKER)?.open === true;
  }
  set makerOpen(open: boolean) {
    this.#choices.write(MAKER, { open });
  }
  remember(color: Color): void {
    const { alpha: _, ...opaque } = color;
    this.recent = [opaque, ...this.recent.filter((c) => colorKey(c) !== colorKey(color))].slice(0, RECENT_COUNT);
    this.#choices.write(RECENT, this.recent);
  }
  readonly #click = (event: MouseEvent): void => {
    if (!this.isColor(event.target)) return;
    // The browser would open a dialog of its own.
    event.preventDefault();
    const { target } = event;
    const open = this.#windows.find(({ input }) => input === target);
    if (open) open.popover.close(true);
    else this.open(target);
  };
  readonly #key = (event: KeyboardEvent): void => {
    if (!this.isColor(event.target) || !["Enter", " ", "ArrowDown"].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    this.open(event.target);
  };
  /** A color field that the page changed itself. */
  readonly #changed = (event: Event): void => {
    if (this.choosing || !this.isColor(event.target)) return;
    const color: Color = { kind: "rgb", value: event.target.value.slice(1).toUpperCase() };
    holdColor(event.target, applyColorEdit(colorValue(event.target), { kind: "color", color }), this.theme());
  };
  readonly #shown = (event: Event): void => {
    for (const window of this.#windows) if (window.input === event.target) window.update();
  };
  readonly #settled = (): void => {
    for (const window of [...this.#windows]) window.settle();
  };
  /** The field that the popover is open for. */
  get target(): HTMLInputElement | undefined {
    return this.#windows[0]?.input;
  }
  open(target: HTMLInputElement, opener?: ColorPickerOpener): void {
    const window = new ColorWindow(this, target, opener);
    if (!this.#windows.length) this.#subject = this.#options.subject?.();
    this.#windows.push(window);
    window.open();
  }
  closed(window: ColorWindow): void {
    this.#windows = this.#windows.filter((other) => other !== window);
  }
  /** The view changed. The popover stays open through a change of the document, such as one that others made. */
  update(): void {
    if (this.#windows.length && this.#subject !== this.#options.subject?.()) this.close();
  }
  close(focus = false): void {
    this.#windows[0]?.popover.close(focus);
  }
  dispose(): void {
    this.close();
    this.root.removeAttribute(EDITOR_ROOT);
    this.root.removeEventListener("click", this.#click);
    this.root.removeEventListener("keydown", this.#key);
    this.root.removeEventListener("input", this.#changed, true);
    this.root.removeEventListener("change", this.#changed, true);
    this.root.removeEventListener(COLOR_DISPLAY_EVENT, this.#shown, true);
    this.root.removeEventListener(PROPERTY_EDIT_END, this.#settled);
  }
}

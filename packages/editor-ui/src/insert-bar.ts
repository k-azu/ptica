// The one row of tools below the slide. A press on a tool, or on what its menu offers, gives the person a new thing to put
// where they want it. The canvas does the placing.
import { ContextMenu } from "@ptica/canvas";
import { addPlaceholder, type PlaceholderKind } from "@ptica/core/app-api";
import { EDGE_GAP } from "./bubble-place.ts";
import type { DesignCommands } from "./design-commands.ts";
import { kindChoices } from "./design-fields.ts";
import { type IconName, icon } from "./editor-shell.ts";
import type { EditorUiContext, EditorUiExtension, EditorUiMenuItem, EditorUiToolbarMenu } from "./extensions.ts";
import { showFieldProblem } from "./field-problem.ts";
import { type ControlKeys, nameIcon, propertyIcon } from "./icon-controls.ts";
import { listBox } from "./list.ts";
import { numberProblem } from "./number-field.ts";
import { Popover } from "./popover.ts";
import { PropertyFields } from "./property-fields.ts";
import { shapeGallery } from "./shape-gallery.ts";
import type { ViewChoices } from "./view-storage.ts";

interface InsertBarHost {
  /** Holds what the tools open. */
  readonly root: HTMLElement;
  readonly toolbar: HTMLElement;
  readonly ui: EditorUiContext;
  readonly designs: DesignCommands;
  readonly extensions: readonly EditorUiExtension[];
  /** The extensions whose things are in そのほか. Default: all of them. */
  readonly offered: readonly string[] | undefined;
  readonly choices: ViewChoices;
}

interface Tool {
  readonly button: HTMLButtonElement;
  /** Whether what the canvas is doing comes from this tool. */
  active(tool: string | undefined): boolean;
  available?(): boolean;
}

/** Between the row and what opens above it, in CSS px. */
const GAP = 8;
/** What the row of a gallery or a table leaves free above it on a high screen. */
const MOST_HEIGHT = 440;
/** The table that the grid offers. A larger one is typed. */
const GRID = { rows: 6, columns: 8 };
/** The most rows, and the most columns, of a table in a document. */
const MOST_CELLS = 100;
/** The state of the canvas while a drawing tool of an extension has the input. */
const DRAWING = "draw";

export class InsertBar {
  readonly #h: InsertBarHost;
  readonly #doc: Document;
  readonly #tools: Tool[] = [];
  readonly #shapes: HTMLButtonElement;
  readonly #tables: HTMLButtonElement;
  readonly #others: HTMLButtonElement;
  readonly #placeholders: HTMLButtonElement;
  /** The lines that set a tool apart from the others, which show with it. */
  readonly #lines: { readonly element: HTMLElement; readonly tool: HTMLButtonElement }[] = [];
  readonly #menu: ContextMenu;
  #popover: Popover | undefined;

  constructor(host: InsertBarHost) {
    const { root, toolbar, ui, extensions } = host;
    this.#h = host;
    this.#doc = toolbar.ownerDocument;
    this.#menu = new ContextMenu(root);
    const { canvas } = ui;
    const onSlide = () => !canvas.state.design;

    this.#placeholders = this.#tool("入力枠", "plus", (event) => this.#openPlaceholders(event.detail === 0), {
      active: () => false,
      opens: "menu",
      available: () => !onSlide(),
    });
    this.#lines.push({ element: this.#line(), tool: this.#placeholders });
    this.#tool("テキスト", "text", () => this.#start("text", () => canvas.place({ kind: "text" })), {
      active: (tool) => tool === "text",
      keys: "insertText",
    });
    this.#shapes = this.#tool("図形", "shape", () => this.openShapes(), {
      active: (tool) => tool === "shape" || tool === "line" || tool === DRAWING,
      opens: "dialog",
    });
    this.#tool("画像", "image", () => this.#start("image", () => canvas.images.choose()), {
      active: (tool) => tool === "image",
      keys: "insertImage",
    });
    this.#tables = this.#tool("表", "table", () => this.openTables(), {
      active: (tool) => tool === "table",
      opens: "dialog",
      available: onSlide,
    });
    const menus = extensions.flatMap(({ id, toolbarMenus = [] }) => toolbarMenus.map((menu) => ({ id, menu })));
    for (const { id, menu } of menus) {
      const button = this.#tool(menu.label, menu.icon, () => this.#open(button, `${menu.label}を挿入`, (own) => this.#choices(own, menu)), {
        active: (tool) => tool === id,
        opens: "dialog",
        available: () => onSlide() && (menu.available?.(ui) ?? true),
      });
    }

    const line = this.#line();
    const named = new Set(["text", "shape", "line", "image", "table", DRAWING, ...menus.map(({ id }) => id)]);
    this.#others = this.#tool("そのほか", undefined, (event) => this.#openOthers(event.detail === 0), {
      active: (tool) => tool !== undefined && !named.has(tool),
      opens: "menu",
      available: () => onSlide() && this.#otherItems().length > 0,
    });
    this.#lines.push({ element: line, tool: this.#others });
    toolbar.addEventListener("keydown", this.#key);
    this.refresh();
  }

  /** Shows the tool that the person has, while they choose the place of a thing. */
  update(): void {
    const { mode } = this.#h.ui.canvas.state;
    const tool = mode.kind === "place" ? mode.tool : mode.kind === "draw" ? DRAWING : undefined;
    for (const { button, active } of this.#tools) {
      const pressed = active(tool);
      // One that is off would not show that it is open.
      if (pressed || !button.hasAttribute("aria-haspopup")) button.setAttribute("aria-pressed", String(pressed));
      else button.removeAttribute("aria-pressed");
    }
  }

  /** Offers what a slide of the document can hold, or a layout, after another one took its place. */
  refresh(): void {
    this.#popover?.close();
    this.#menu.close(false);
    for (const { button, available } of this.#tools) button.hidden = !(available?.() ?? true);
    for (const { element, tool } of this.#lines) element.hidden = tool.hidden;
    this.#reach(this.#shown()[0]!);
    this.update();
  }

  dispose(): void {
    this.#popover?.close();
    this.#menu.dispose();
  }

  openShapes(): void {
    const { ui, extensions, choices } = this.#h;
    this.#open(this.#shapes, "図形を挿入", (popover) => {
      popover.element.classList.add("pg-shape-popover");
      return shapeGallery(popover.element, {
        geometries: extensions.flatMap((extension) => extension.geometries?.(ui) ?? []),
        tools: extensions
          .flatMap(({ shapeMenu = [] }) => shapeMenu.filter((item) => item.available?.(ui) ?? true))
          .map((item) => ({
            label: item.label,
            title: item.title,
            run: () => {
              popover.close();
              item.run(ui);
            },
          })),
        choices,
        insert: (insertion, after) => {
          popover.close();
          ui.canvas.place(insertion, after);
        },
      });
    });
  }

  openTables(): void {
    this.#open(this.#tables, "表を挿入", (popover) => this.#table(popover));
  }

  #tool(
    name: string,
    picture: IconName | undefined,
    run: (event: MouseEvent) => void,
    { opens, keys, ...tool }: Omit<Tool, "button"> & { opens?: "dialog" | "menu"; keys?: ControlKeys },
  ): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.tabIndex = -1;
    nameIcon(button, picture ? `${name}を挿入` : name, keys);
    if (picture) {
      const text = this.#doc.createElement("span");
      text.className = "pg-button-label";
      text.textContent = name;
      button.append(icon(this.#doc, picture), text);
    } else button.append(propertyIcon(this.#doc, "more"));
    if (opens) {
      button.setAttribute("aria-haspopup", opens);
      button.setAttribute("aria-expanded", "false");
    }
    if (opens && picture) {
      const sign = propertyIcon(this.#doc, "chevron");
      sign.classList.add("pg-toolbar-chevron");
      button.append(sign);
    }
    button.addEventListener("click", run);
    this.#h.toolbar.append(button);
    this.#tools.push({ button, ...tool });
    return button;
  }

  #line(): HTMLElement {
    const line = this.#doc.createElement("span");
    line.className = "pg-toolbar-separator";
    this.#h.toolbar.append(line);
    return line;
  }

  /** Gives the person a tool, or takes it away again when they have it. */
  #start(tool: string, start: () => void): void {
    const { canvas } = this.#h.ui;
    const { mode } = canvas.state;
    if (mode.kind === "place" && mode.tool === tool) canvas.exitMode("place");
    else start();
  }

  // The keyboard: Tab stops at the row once, and the arrows move in it.

  #shown(): HTMLButtonElement[] {
    return this.#tools.flatMap(({ button }) => (button.hidden ? [] : [button]));
  }
  #reach(button: HTMLButtonElement): void {
    for (const tool of this.#tools) tool.button.tabIndex = tool.button === button ? 0 : -1;
  }
  readonly #key = (event: KeyboardEvent): void => {
    if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
    const shown = this.#shown();
    const index = shown.indexOf(event.target as HTMLButtonElement);
    if (index < 0) return;
    const moves: Record<string, number> = { ArrowLeft: index - 1, ArrowRight: index + 1, Home: 0, End: shown.length - 1 };
    const next = moves[event.key];
    if (next !== undefined) {
      const button = shown[(next + shown.length) % shown.length]!;
      this.#reach(button);
      button.focus({ preventScroll: true });
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const button = shown[index]!;
      if (button.hasAttribute("aria-haspopup") && button.getAttribute("aria-expanded") !== "true") button.click();
    } else return;
    event.preventDefault();
    event.stopPropagation();
  };

  // What the tools open

  /** Opens something above a tool, or closes it when it is open. fill returns what gets the focus. */
  #open(button: HTMLButtonElement, label: string, fill: (popover: Popover) => { focus(): void }): void {
    const open = this.#popover;
    if (open?.opener === button) {
      open.close(true);
      return;
    }
    this.#menu.close(false);
    this.#reach(button);
    const popover = new Popover(button, {
      label,
      role: "dialog",
      className: "pg-insert-popover",
      place: () => {
        const { element } = popover;
        const top = this.#h.toolbar.getBoundingClientRect().top - GAP;
        element.style.maxHeight = `${Math.min(MOST_HEIGHT, top - EDGE_GAP)}px`;
        return this.#above(button, element.getBoundingClientRect());
      },
      onClose: () => {
        if (this.#popover === popover) this.#popover = undefined;
      },
    });
    this.#popover = popover;
    const content = fill(popover);
    popover.position();
    content.focus();
  }

  #above(button: HTMLButtonElement, { width, height }: { width: number; height: number }): { left: number; top: number } {
    const right = this.#doc.defaultView!.innerWidth - EDGE_GAP - width;
    return {
      left: Math.max(EDGE_GAP, Math.min(button.getBoundingClientRect().left, right)),
      top: this.#h.toolbar.getBoundingClientRect().top - GAP - height,
    };
  }

  #otherItems(): readonly EditorUiMenuItem[] {
    const { extensions, offered, ui } = this.#h;
    return extensions.flatMap(({ id, insert }) =>
      insert && (offered?.includes(id) ?? true) && (insert.available?.(ui) ?? true) ? [insert] : [],
    );
  }
  #openOthers(byKey: boolean): void {
    const { ui } = this.#h;
    const button = this.#others;
    this.#popover?.close();
    this.#reach(button);
    this.#menu.open(
      this.#otherItems().map((item) => ({ label: item.label, run: () => item.run(ui) })),
      (size) => this.#above(button, size),
      byKey ? button : ui.canvas.view.layout.surface.querySelector<HTMLElement>(".pg-canvas")!,
      "そのほか",
      button,
    );
  }

  /** A new placeholder goes in its usual place at once, and the person can move it from there. */
  #openPlaceholders(byKey: boolean): void {
    const { ui, designs } = this.#h;
    const { canvas } = ui;
    const button = this.#placeholders;
    const design = designs.shown;
    if (!design) return;
    this.#popover?.close();
    this.#reach(button);
    const add = (kind: PlaceholderKind) => {
      const id = `placeholder-${crypto.randomUUID()}`;
      ui.edit((deck) => addPlaceholder(deck, design.id, id, kind), "入力枠の追加");
      canvas.select([id]);
      canvas.focus();
    };
    this.#menu.open(
      kindChoices(design).map(({ kind, label, reason }) => ({
        id: `placeholder-${kind}`,
        label,
        ...(reason !== undefined && { disabled: true, reason }),
        run: () => add(kind),
      })),
      (size) => this.#above(button, size),
      byKey ? button : canvas.view.layout.surface.querySelector<HTMLElement>(".pg-canvas")!,
      "入力枠",
      button,
    );
  }

  /** The things of the menu of an extension, with their pictures. The ones that are used less come when the person asks. */
  #choices(popover: Popover, { label, items, first = items.length, columns, picture, insert }: EditorUiToolbarMenu): { focus(): void } {
    const { element } = popover;
    const draw = (count: number) => {
      element.replaceChildren();
      const list = listBox(element, {
        label: `${label}の種類`,
        items: items.slice(0, count).map(([value, name]) => ({ value, label: name, picture: (doc) => picture(value, doc) })),
        value: undefined,
        columns,
        choose: (value) => {
          popover.close();
          insert(value, this.#h.ui);
        },
      });
      if (count < items.length)
        element.append(
          this.#row("ほかの種類", () => {
            const all = draw(items.length);
            popover.position();
            all.focus();
          }),
        );
      return list;
    };
    return draw(first);
  }

  /** The size of a table: from a grid under the pointer, or typed. */
  #table(popover: Popover): { focus(): void } {
    const { element } = popover;
    const insert = (rows: number, columns: number) => {
      popover.close();
      this.#h.ui.canvas.place({ kind: "table", rows, columns });
    };
    const size = this.#doc.createElement("p");
    size.className = "pg-table-size";
    size.setAttribute("aria-hidden", "true");
    const grid = this.#doc.createElement("div");
    grid.className = "pg-table-grid";
    grid.setAttribute("role", "group");
    grid.setAttribute("aria-label", "表の行数と列数");
    grid.style.setProperty("--pg-columns", String(GRID.columns));
    const cells = Array.from({ length: GRID.rows * GRID.columns }, (_, index) => {
      const row = Math.floor(index / GRID.columns),
        column = index % GRID.columns;
      const cell = this.#doc.createElement("button");
      cell.type = "button";
      cell.setAttribute("aria-label", `${row + 1}行 × ${column + 1}列`);
      cell.addEventListener("pointermove", () => show(row, column));
      cell.addEventListener("focus", () => show(row, column));
      cell.addEventListener("click", () => insert(row + 1, column + 1));
      return { cell, row, column };
    });
    const at = (row: number, column: number) => cells[row * GRID.columns + column]!.cell;
    const show = (rows: number, columns: number) => {
      size.textContent = `${rows + 1}行 × ${columns + 1}列`;
      for (const { cell, row, column } of cells) {
        cell.toggleAttribute("data-on", row <= rows && column <= columns);
        cell.tabIndex = row === rows && column === columns ? 0 : -1;
      }
    };
    grid.addEventListener("keydown", (event) => {
      const own = cells.find(({ cell }) => cell === event.target);
      const [down, right] = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[event.key] ?? [];
      if (!own || down === undefined || right === undefined) return;
      event.preventDefault();
      cells.find(({ row, column }) => row === own.row + down && column === own.column + right)?.cell.focus();
    });
    grid.append(...cells.map(({ cell }) => cell));
    const typed = this.#row("行数と列数を入力", () => {
      const host = this.#doc.createElement("div");
      element.replaceChildren(host);
      const fields = new PropertyFields(host);
      const range = { whole: true, min: 1, max: MOST_CELLS };
      const rows = fields.number("rows", "行数", 3, range);
      const columns = fields.number("columns", "列数", 3, range);
      const finish = () => {
        const wrong = [rows, columns].find((field) => numberProblem(field));
        if (wrong) {
          showFieldProblem(wrong, numberProblem(wrong));
          wrong.focus();
        } else insert(fields.stored("rows"), fields.stored("columns"));
      };
      fields.button("表を挿入", finish);
      host.addEventListener("keydown", (event) => {
        if (event.key !== "Enter" || event.isComposing || !(event.target as Element).matches("input")) return;
        event.preventDefault();
        finish();
      });
      popover.position();
      rows.focus();
    });
    show(2, 2);
    const copied = this.#h.ui.canvas.menu.command("paste-table")!;
    const paste = this.#row(copied.label, () => {
      popover.close();
      copied.run!();
    });
    element.append(size, grid, typed, paste);
    return at(2, 2);
  }

  /** An action below what a menu offers. */
  #row(label: string, run: () => void): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.className = "pg-popover-row";
    button.textContent = label;
    button.addEventListener("click", run);
    return button;
  }
}

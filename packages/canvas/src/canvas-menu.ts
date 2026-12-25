import { OperationError } from "@ptica/core/app-api";
import {
  addConnector,
  align,
  applyOperation,
  type ConnectorKind,
  changeTableAxis,
  childFrameToParent,
  clearTableCells,
  deleteElements,
  distribute,
  distributeTableAxis,
  duplicateElements,
  fitImage,
  fitTableRows,
  type GroupElement,
  getTextBody,
  groupElements,
  inBoundGroup,
  isConnectionTarget,
  isLineGeometry,
  lineConnectionSites,
  lineEndpoints,
  linkAt,
  locateElement,
  mergeTableCells,
  moveLineEnd,
  type Operation,
  reorderElements,
  type ShapeElement,
  type SlideElement,
  setConnectorKind,
  splitTableCell,
  stepElements,
  supportsTransform,
  type TableElement,
  themedDeck,
  ungroupElements,
} from "@ptica/core/engine";
import { measureTableCellHeights } from "@ptica/renderer/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { shownSurface, siblingIds, withElement } from "./canvas-state.ts";
import { COMMAND_NAMES } from "./command-names.ts";
import type { MenuItem, MenuPlace } from "./context-menu.ts";
import { editFailed, REFUSALS } from "./failure.ts";
import { MAX_AXIS } from "./html-table-clipboard.ts";
import { type CanvasKeyName, canvasKeys, textKeys } from "./key-table.ts";
import { followLink } from "./text-link.ts";

type Command = keyof typeof COMMAND_NAMES;

/** A menu as the ids of its items, in their order. An array is a submenu, named by its first id. Null separates groups. */
type MenuList = readonly (Command | null | readonly [Command, ...Command[]])[];

const ORDER = ["order", "order-front", "order-forward", "order-backward", "order-back"] as const;
const ALIGN = [
  "align",
  "align-left",
  "align-center",
  "align-right",
  "align-top",
  "align-middle",
  "align-bottom",
  "distribute-horizontal",
  "distribute-vertical",
] as const;
const TABLE_SIZES = ["table-sizes", "fit-rows", "distribute-rows", "distribute-columns"] as const;

/** The menus by what a person opens them on. An item that does not apply to the selection is left out. */
const MENUS = {
  elements: [
    ...(["cut", "copy", "paste", "copy-format", "paste-format", null, "duplicate", "delete", null, "select-more", null] as const),
    ORDER,
    ALIGN,
    "group",
    "ungroup",
    ["connect", "connect-straight", "connect-elbow", "connect-curved"],
    ["connect-ends", "connect-start", "connect-end"],
    ["image", "replace-image", "crop-image", "contain-image", "cover-image"],
    TABLE_SIZES,
    "edit-text",
    "edit-points",
    "page-number-to-text",
    null,
    "copy-image",
  ],
  cells: [
    ...(["cut", "copy", "paste", "clear-cells", null] as const),
    ...(["row-before", "row-after", "delete-row", "column-before", "column-after", "delete-column", null] as const),
    "merge-cells",
    "split-cell",
    TABLE_SIZES,
    null,
    "delete-table",
  ],
  text: ["cut", "copy", "paste", "paste-plain", null, "open-link", "select-all"],
  slide: ["paste", "select-all", null, "insert-text", "insert-image", "insert-table"],
  points: ["remove-point", "straighten-point"],
} as const satisfies Record<string, MenuList>;

/** Left out of the menu, and not dimmed, while it cannot be used: few cells are merged. */
const ONLY_USABLE: Command = "split-cell";

/** The keys of the commands that have one. */
const KEYS: Partial<Record<Command, CanvasKeyName>> = {
  cut: "cut",
  copy: "copy",
  paste: "paste",
  "copy-format": "copyFormat",
  "paste-format": "pasteFormat",
  duplicate: "duplicate",
  delete: "delete",
  "clear-cells": "delete",
  "remove-point": "delete",
  "select-all": "selectAll",
  group: "group",
  ungroup: "ungroup",
  "order-front": "orderFront",
  "order-forward": "orderForward",
  "order-backward": "orderBackward",
  "order-back": "orderBack",
  "insert-text": "insertText",
  "insert-image": "insertImage",
};

/** What the context menu uses of the canvas. */
type MenuHost = Pick<
  CanvasHost,
  | "doc"
  | "editor"
  | "model"
  | "editing"
  | "clipboard"
  | "formatCopied"
  | "copyFormat"
  | "pasteFormat"
  | "paste"
  | "selectedTable"
  | "selectedCells"
  | "editStructure"
  | "focus"
  | "select"
  | "insertion"
  | "chooseImage"
  | "startEditing"
  | "startCropping"
  | "startVertexEditing"
  | "points"
  | "options"
  | "shownDeck"
  | "describe"
  | "selectSlide"
  | "showFailure"
>;

/** The menu of what is selected, which a right click on it opens. */
export interface CanvasMenuApi {
  /** The items for what is selected now, before the contextMenu option of the host changes them. */
  items(): (MenuItem | null)[];
  /** The command with an id for what is selected now, also when its menu leaves it out, or undefined when it does not apply. */
  command(id: string): MenuItem | undefined;
  /**
   * Opens the menu. `first` holds items to show before the others. `focus` gets the focus when the person closes the menu
   * without a choice, by default the slide or the text being edited. `button` is what opens the menu: it says whether the
   * menu is open, and opening it again closes the menu.
   */
  open(place: MenuPlace, options?: { first?: readonly (MenuItem | null)[]; focus?: HTMLElement | undefined; button?: HTMLElement }): void;
}

/** What a command does, and why it cannot be done now. */
interface Action {
  /** Names what the command does to the selection, where that says more than its name. */
  readonly label?: string;
  readonly run?: () => void;
  /** What the command does it to, for the person to choose, in place of `run`. */
  readonly children?: (MenuItem | null)[];
  readonly reason?: string | false | undefined;
}
/** Tells about a command, or undefined when it does not apply to the selection. */
type Definition = (label: string) => Action | undefined;
type Definitions = { readonly [id in Command]?: Definition | undefined };

/** Why a group cannot be taken apart, or undefined when it can: a table or chart in it would stay turned or flipped. */
function keepsTogether(group: GroupElement): string | undefined {
  const turned = group.children.some((child) => {
    const { rot, flipH, flipV } = childFrameToParent(group.frame, child.frame);
    return !supportsTransform(child) && (rot !== 0 || flipH || flipV);
  });
  return turned ? "表やグラフがあるグループは、回転と反転を戻すと解除できます" : undefined;
}

/** The commands of the canvas and its context menus. */
export class CanvasMenu {
  readonly #h: MenuHost;

  constructor(host: MenuHost) {
    this.#h = host;
  }

  /** `at` is where the person opened the menu, in client coordinates. What they paste goes there. */
  items(at?: { x: number; y: number }): (MenuItem | null)[] {
    const h = this.#h;
    const { ids } = h.model.elements;
    const list: MenuList =
      MENUS[
        h.model.mode.kind === "vertices" ? "points" : h.editing ? "text" : !ids.length ? "slide" : h.selectedTable() ? "cells" : "elements"
      ];
    const commands = this.#commands(at);
    const items = list.flatMap((entry): (MenuItem | null)[] => {
      if (typeof entry === "string") {
        const item = this.#item(entry, commands[entry]);
        return item && !(entry === ONLY_USABLE && item.disabled) ? [item] : [];
      }
      if (!entry) return [null];
      const [id, ...inside] = entry;
      const children = inside.flatMap((child) => this.#item(child, commands[child]) ?? []);
      return children.length ? [{ id, label: COMMAND_NAMES[id], children }] : [];
    });
    return items.filter((item, i) => item || (items[i - 1] && items.slice(i).some(Boolean)));
  }

  command(id: string): MenuItem | undefined {
    return Object.hasOwn(COMMAND_NAMES, id) ? this.#item(id as Command, this.#commands()[id as Command]) : undefined;
  }

  #item(id: Command, definition: Definition | undefined): MenuItem | undefined {
    const label = COMMAND_NAMES[id];
    const action = definition?.(label);
    if (!action) return undefined;
    const { platform } = this.#h.doc.defaultView!.navigator;
    const key = KEYS[id];
    const shortcut = id === "paste-plain" ? textKeys.label("pastePlain", platform) : key && canvasKeys.label(key, platform);
    return {
      id,
      label: action.label ?? label,
      disabled: !!action.reason,
      ...(action.reason && { reason: action.reason }),
      ...(shortcut && { shortcut }),
      ...(action.run && { run: action.run }),
      ...(action.children && { children: action.children }),
    };
  }

  #commands(at?: { x: number; y: number }): Definitions {
    const h = this.#h;
    const { deck } = h.editor;
    const ids = [...h.model.elements.ids];
    const elements = ids.flatMap((id) => locateElement(deck, id)?.element ?? []);
    const slide = shownSurface(h.model, deck);
    const single = elements.length === 1 ? elements[0] : undefined;
    const bound = inBoundGroup(deck, ids) && REFUSALS["bound-group"];
    const none = !ids.length && "先に選んでください";
    const paste =
      (plain: boolean): Definition =>
      () => ({ run: () => void h.paste({ at, plain }) });
    const common: Definitions = {
      paste: paste(false),
      "paste-plain": paste(true),
      "paste-table": () => ({ run: () => void h.paste({ table: true }) }),
      "select-all": () => ({
        run: () => (h.editing ? this.#inText("selectAll") : h.select(slide!.elements.map(({ id }) => id))),
        reason: !h.editing && !slide?.elements.length && "スライドに何もありません",
      }),
      "insert-text": () => ({ run: () => h.insertion.place({ kind: "text" }) }),
      "insert-image": () => ({ run: () => h.chooseImage() }),
      "insert-table": () => ({ run: () => h.insertion.place({ kind: "table", rows: 3, columns: 3 }) }),
    };
    if (h.editing) {
      const { elementId, cellId, textSlot, range } = h.editing;
      const { from, to } = range;
      const reason = from === to && "文字を選んでください";
      const copy =
        (command: "cut" | "copy"): Definition =>
        () => ({ run: () => this.#inText(command), reason });
      const link = linkAt(getTextBody(deck, elementId, cellId, textSlot), to)?.link;
      return {
        ...common,
        cut: copy("cut"),
        copy: copy("copy"),
        ...(link && { "open-link": () => ({ run: () => followLink(h, link) }) }),
        ...(single?.type === "table" && this.#table(single)),
      };
    }
    return {
      ...common,
      cut: () => ({ run: () => h.clipboard.copySelection(true), reason: none || (!h.selectedTable() && bound) }),
      copy: () => ({ run: () => h.clipboard.copySelection(), reason: none }),
      "copy-image": () => ({ run: () => h.clipboard.copyImage("selection"), reason: none }),
      "copy-format": () => ({ run: () => void h.copyFormat(), reason: none }),
      "paste-format": () => ({ run: () => void h.pasteFormat(), reason: none || (!h.formatCopied && "先に書式をコピーしてください") }),
      duplicate: this.#edit(() => duplicateElements(h.editor.deck, ids), none || bound),
      delete: this.#edit(() => deleteElements(h.editor.deck, ids), none || bound),
      ...(ids.length && this.#arrange(ids, elements, bound)),
      ...(single?.type === "shape" && this.#shape(single)),
      ...(single?.type === "image" && {
        "replace-image": () => ({ run: () => h.chooseImage(single.id) }),
        "crop-image": () => ({ run: () => h.startCropping(single.id) }),
        "contain-image": this.#edit(() => fitImage(h.editor.deck, single.id, "contain")),
        "cover-image": this.#edit(() => fitImage(h.editor.deck, single.id, "cover")),
      }),
      ...(single?.type === "table" && this.#table(single)),
    };
  }

  /** A change of the document, with the name of the command in the history. */
  #edit(run: () => Operation[], reason?: Action["reason"]): Definition {
    return (label) => ({ run: () => this.#h.editStructure(run, { label }), reason });
  }

  /** Lets the browser do a command in the text being edited, which has the selection back by then. */
  #inText(command: "cut" | "copy" | "selectAll"): void {
    this.#h.focus();
    if (this.#h.doc.execCommand(command) || command === "selectAll") return;
    const error = new OperationError("unsupported-environment", "The page cannot write to the clipboard.");
    this.#h.showFailure(editFailed(COMMAND_NAMES[command]), error);
  }

  #arrange(ids: string[], elements: readonly SlideElement[], bound: string | false): Definitions {
    const h = this.#h;
    const { slideSize } = h.editor.deck;
    // Commands that join elements need them side by side, on the slide or in one group.
    const together = new Set(ids.map((id) => h.model.elements.parents.get(id))).size === 1;
    const beside = siblingIds(h.model, h.shownDeck());
    const edge = (side: Parameters<typeof align>[2]) =>
      this.#edit(() => align(h.editor.deck, ids, side, ids.length === 1 ? { x: 0, y: 0, ...slideSize } : undefined));
    const spread = (axis: "horizontal" | "vertical") =>
      this.#edit(() => distribute(h.editor.deck, ids, axis), ids.length < 3 && "3つ以上選んでください");
    const groups = elements.filter((element) => element.type === "group");
    const connect = (kind: ConnectorKind): Definition | undefined =>
      elements.length === 2 && together && !bound && elements.every(isConnectionTarget)
        ? this.#edit(() => this.#connect(ids[0]!, ids[1]!, kind))
        : undefined;
    return {
      ...(beside.length > 1 && {
        "select-more": () => ({
          children: beside.map((id) => {
            const checked = ids.includes(id);
            const next = () => (checked ? ids.filter((selected) => selected !== id) : withElement(h.model, h.shownDeck(), id));
            return { label: h.describe(id), checked, toggles: true, run: () => h.select(next()) };
          }),
        }),
      }),
      "order-front": this.#edit(() => reorderElements(h.editor.deck, ids, "front")),
      "order-forward": this.#edit(() => stepElements(h.editor.deck, ids, "forward")),
      "order-backward": this.#edit(() => stepElements(h.editor.deck, ids, "backward")),
      "order-back": this.#edit(() => reorderElements(h.editor.deck, ids, "back")),
      "align-left": edge("left"),
      "align-center": edge("center"),
      "align-right": edge("right"),
      "align-top": edge("top"),
      "align-middle": edge("middle"),
      "align-bottom": edge("bottom"),
      "distribute-horizontal": spread("horizontal"),
      "distribute-vertical": spread("vertical"),
      group: this.#edit(
        () => groupElements(h.editor.deck, ids, `group-${crypto.randomUUID()}`),
        bound || (ids.length < 2 ? "2つ以上選んでください" : !together && "別々のグループの中のものは、グループにできません"),
      ),
      ...(groups.length && {
        ungroup: this.#edit(
          () => ungroupElements(h.editor.deck, ids),
          !together || groups.length < elements.length
            ? "グループだけを選んでください"
            : groups.map(keepsTogether).find((reason) => reason),
        ),
      }),
      "connect-straight": connect("straight"),
      "connect-elbow": connect("elbow"),
      "connect-curved": connect("curved"),
    };
  }

  #connect(from: string, to: string, kind: ConnectorKind): Operation[] {
    const { deck } = this.#h.editor;
    const id = `connector-${crypto.randomUUID()}`;
    const operations = addConnector(deck, id, from, to, kind === "straight" ? "straight" : "auto");
    if (kind !== "curved") return operations;
    const connected = operations.reduce((next, operation) => applyOperation(next, operation).deck, deck);
    return [...operations, ...setConnectorKind(connected, locateElement(connected, id)!.element as ShapeElement, kind)];
  }

  /** What an end of a line can connect to, at the point of it that is nearest to the other end. */
  #lineEnd(line: ShapeElement, end: "start" | "end"): Definition {
    const h = this.#h;
    return (label) => {
      const { deck } = h.editor;
      const points = lineEndpoints(line);
      const other = points[end === "start" ? "end" : "start"];
      const far = ({ x, y }: { x: number; y: number }) => Math.hypot(x - other.x, y - other.y);
      const sites = lineConnectionSites(deck, line.id);
      const nearest = (id: string) => sites.filter(({ elementId }) => elementId === id).toSorted((a, b) => far(a) - far(b))[0]!;
      const connected = line.connections?.[end]?.elementId;
      const move = (point: { x: number; y: number }, tolerance: 0 | null) =>
        h.editStructure(() => moveLineEnd(deck, line.id, end, point, tolerance), { label });
      return {
        children: [
          { label: "つながない", checked: !connected, run: () => connected && move(points[end], null) },
          null,
          ...[...new Set(sites.map(({ elementId }) => elementId))].map((id) => ({
            label: h.describe(id),
            checked: id === connected,
            run: () => id !== connected && move(nearest(id), 0),
          })),
        ],
        reason: !sites.length && "つなぐものがありません",
      };
    };
  }

  #shape(shape: ShapeElement): Definitions {
    if (shape.pageNumber && this.#h.model.design) return {};
    if (shape.pageNumber)
      return {
        "page-number-to-text": this.#edit(() => [{ type: "setElementProps", elementId: shape.id, props: { pageNumber: null } }]),
      };
    const h = this.#h;
    const { points } = h;
    if (h.model.mode.kind === "vertices") {
      const refusal = points.removeRefusal();
      return {
        "remove-point": () => ({ run: () => points.remove(), reason: refusal && REFUSALS[refusal] }),
        "straighten-point": () => ({
          run: () => points.straighten(),
          reason: !points.curves().length && "曲がった線か、その端の点を選んでください",
        }),
      };
    }
    // The document keeps the outline of a freeform as the data of an extension.
    const drawn = locateElement(h.editor.drawingDeck(), shape.id)?.element;
    const freeform = drawn?.type === "shape" && h.options.adjustments?.handles(drawn).some(({ kind }) => kind === "vertex");
    return {
      ...(isLineGeometry(shape.geometry) &&
        !shape.text && { "connect-start": this.#lineEnd(shape, "start"), "connect-end": this.#lineEnd(shape, "end") }),
      ...(shape.text && { "edit-text": () => ({ run: () => h.startEditing(shape.id) }) }),
      ...(freeform && { "edit-points": () => ({ run: () => h.startVertexEditing(shape.id) }) }),
    };
  }

  #table(table: TableElement): Definitions {
    const h = this.#h;
    const range = h.selectedTable()?.range,
      cell = table.cells.find((c) => c.id === h.model.cells?.focus);
    // One row or column has nothing to be even with, so the whole table is meant.
    const evenOut = (axis: "row" | "column", start = 0, span = 1) =>
      distributeTableAxis(h.editor.deck, table.id, axis, ...(span > 1 ? ([start, span] as const) : []));
    const measured = () => {
      const { deck } = h.editor;
      return measureTableCellHeights(themedDeck(deck, h.model.slideId), table, { document: h.doc });
    };
    const whole: Definitions = {
      "fit-rows": this.#edit(() => fitTableRows(h.editor.deck, table.id, measured(), "fit")),
      "distribute-rows": this.#edit(
        () => evenOut("row", range?.row, range?.rowSpan),
        table.rows.length < 2 && "行が2つ以上ある表で使えます",
      ),
      "distribute-columns": this.#edit(
        () => evenOut("column", range?.column, range?.columnSpan),
        table.columns.length < 2 && "列が2つ以上ある表で使えます",
      ),
      "delete-table": this.#edit(() => deleteElements(h.editor.deck, [table.id])),
    };
    if (!range || !cell) return whole;
    // As many rows or columns as the selected cells cover, which the name tells.
    const change =
      (axis: "row" | "column", place: "before" | "after" | "delete"): Definition =>
      (name) => {
        const [start, count, total, unit] =
          axis === "row"
            ? [range.row, range.rowSpan, table.rows.length, "行"]
            : [range.column, range.columnSpan, table.columns.length, "列"];
        const label = `${count > 1 ? count : ""}${name}`;
        const [index, action] =
          place === "delete" ? ([start, "delete"] as const) : ([place === "after" ? start + count : start, "insert"] as const);
        return {
          label,
          run: () => h.editStructure(() => changeTableAxis(h.editor.deck, table.id, axis, index, action, undefined, count), { label }),
          reason:
            action === "delete"
              ? count === total && `すべての${unit}は削除できません`
              : total + count > MAX_AXIS && `${unit}は${MAX_AXIS}${unit}までです`,
        };
      };
    const merged = cell.rowSpan > 1 || cell.columnSpan > 1;
    return {
      ...whole,
      "clear-cells": this.#edit(() => clearTableCells(h.editor.deck, table.id, range)),
      "merge-cells": this.#edit(
        () => mergeTableCells(h.editor.deck, table.id, range),
        h.selectedCells(table).length < 2 && "2つ以上のセルを選んでください",
      ),
      "split-cell": this.#edit(() => splitTableCell(h.editor.deck, table.id, cell.id), !merged && "結合したセルを選んでください"),
      "row-before": change("row", "before"),
      "row-after": change("row", "after"),
      "delete-row": change("row", "delete"),
      "column-before": change("column", "before"),
      "column-after": change("column", "after"),
      "delete-column": change("column", "delete"),
    };
  }
}

import {
  addConnector,
  align,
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
  groupElements,
  inBoundGroup,
  isConnectionTarget,
  locateElement,
  mergeTableCells,
  type Operation,
  reorderElements,
  splitTableCell,
  stepElements,
  supportsTransform,
  themedDeck,
  ungroupElements,
} from "@ptica/core/engine";
import { measureTableCellHeights } from "@ptica/renderer/engine";
import type { CanvasHost } from "./canvas-host.ts";
import type { MenuItem, MenuPlace } from "./context-menu.ts";
import { REFUSALS } from "./failure.ts";

/** What the context menu uses of the canvas. */
type MenuHost = Pick<
  CanvasHost,
  | "doc"
  | "editor"
  | "model"
  | "clipboard"
  | "formatCopied"
  | "copyFormat"
  | "pasteFormat"
  | "selectedTable"
  | "selectedCells"
  | "editStructure"
  | "undo"
  | "redo"
  | "select"
  | "insertBasic"
  | "insertTable"
  | "chooseImage"
  | "startEditing"
  | "startCropping"
>;

/** The menu of what is selected, which a right click on it opens. */
export interface CanvasMenuApi {
  /** The items for what is selected now, before the contextMenu option of the host changes them. */
  items(): (MenuItem | null)[];
  /**
   * Opens the menu. `first` holds items to show before the others. `focus` gets the focus when the person closes the menu
   * without a choice, by default the slide or the text being edited. `button` is what opens the menu: it says whether the
   * menu is open, and opening it again closes the menu.
   */
  open(place: MenuPlace, options?: { first?: readonly (MenuItem | null)[]; focus?: HTMLElement | undefined; button?: HTMLElement }): void;
}

/** The most rows and columns of a table. */
const MAX_AXIS = 100;

/** Why a group cannot be taken apart, or undefined when it can: a table or chart in it would stay turned or flipped. */
function keepsTogether(group: GroupElement): string | undefined {
  const turned = group.children.some((child) => {
    const { rot, flipH, flipV } = childFrameToParent(group.frame, child.frame);
    return !supportsTransform(child) && (rot !== 0 || flipH || flipV);
  });
  return turned ? "表やグラフがあるグループは、回転と反転を戻すと解除できます" : undefined;
}

/** The default items of the context menu. */
export class CanvasMenu {
  private readonly _h: MenuHost;

  constructor(host: MenuHost) {
    this._h = host;
  }

  items(): (MenuItem | null)[] {
    const deck = this._h.editor.deck,
      slide = deck.slides[this._h.model.slideIndex];
    const ids = this._h.model.elements.ids.slice(),
      elements = ids.flatMap((id) => locateElement(deck, id)?.element ?? []);
    const single = elements.length === 1 ? elements[0] : undefined;
    // Commands that join elements need them side by side, on the slide or in one group.
    const together = new Set(ids.map((id) => this._h.model.elements.parents.get(id))).size === 1;
    const bound = inBoundGroup(deck, ids);
    /** A text tells why an item is disabled. */
    const state = (disabled: boolean | string | undefined) =>
      typeof disabled === "string" ? { disabled: true, reason: disabled } : { disabled: disabled === true };
    const action = (label: string, run: () => Operation[], disabled: boolean | string | undefined = false): MenuItem => ({
      label,
      ...state(disabled),
      run: () => this._h.editStructure(run, { label }),
    });
    const items: (MenuItem | null)[] = [
      { id: "undo", label: "元に戻す", disabled: !this._h.editor.canUndo, run: () => this._h.undo() },
      { id: "redo", label: "やり直す", disabled: !this._h.editor.canRedo, run: () => this._h.redo() },
      null,
      {
        id: "cut",
        label: "切り取り",
        ...state(bound ? REFUSALS["bound-group"] : !ids.length),
        run: () => this._h.clipboard.copySelection(true),
      },
      { id: "copy", label: "コピー", disabled: !ids.length, run: () => this._h.clipboard.copySelection() },
      { id: "copy-image", label: "画像としてコピー", disabled: !ids.length, run: () => this._h.clipboard.copyImage("selection") },
      {
        id: "paste",
        label: "貼り付け",
        disabled: !this._h.clipboard.elementClipboard || !slide,
        run: () => this._h.clipboard.pasteElements(this._h.clipboard.elementClipboard!),
      },
      { id: "copy-format", label: "書式をコピー", disabled: !ids.length, run: () => this._h.copyFormat() },
      { id: "paste-format", label: "書式を貼り付け", disabled: !ids.length || !this._h.formatCopied, run: () => this._h.pasteFormat() },
      {
        id: "duplicate",
        ...action("複製", () => duplicateElements(this._h.editor.deck, ids), bound ? REFUSALS["bound-group"] : !ids.length),
      },
      {
        id: "delete",
        ...action(
          ids.length > 1 ? `${ids.length}個を削除` : "削除",
          () => deleteElements(this._h.editor.deck, ids),
          bound ? REFUSALS["bound-group"] : !ids.length,
        ),
      },
      {
        id: "select-all",
        label: "すべて選択",
        disabled: !slide?.elements.length,
        run: () => this._h.select(slide!.elements.map((el) => el.id)),
      },
    ];
    if (!ids.length)
      return [
        ...items,
        null,
        { id: "insert-text", label: "テキストを挿入", run: () => this._h.insertBasic("text") },
        { id: "insert-image", label: "画像を挿入", run: () => this._h.chooseImage() },
        { id: "insert-table", label: "表を挿入", run: () => this._h.insertTable() },
      ];
    items.push(
      null,
      {
        id: "order",
        label: "重なり順",
        children: [
          action("最前面へ", () => reorderElements(this._h.editor.deck, ids, "front")),
          action("前へ", () => stepElements(this._h.editor.deck, ids, "forward")),
          action("後ろへ", () => stepElements(this._h.editor.deck, ids, "backward")),
          action("最背面へ", () => reorderElements(this._h.editor.deck, ids, "back")),
        ],
      },
      {
        id: "align",
        label: "整列",
        children: [
          ...(
            [
              ["left", "左揃え"],
              ["center", "左右中央揃え"],
              ["right", "右揃え"],
              ["top", "上揃え"],
              ["middle", "上下中央揃え"],
              ["bottom", "下揃え"],
            ] as const
          ).map(([edge, label]) => ({
            id: `align-${edge}`,
            ...action(label, () => align(this._h.editor.deck, ids, edge, ids.length === 1 ? { x: 0, y: 0, ...deck.slideSize } : undefined)),
          })),
          ...(
            [
              ["horizontal", "左右に等間隔"],
              ["vertical", "上下に等間隔"],
            ] as const
          ).map(([axis, label]) => ({
            id: `distribute-${axis}`,
            ...action(label, () => distribute(this._h.editor.deck, ids, axis), ids.length < 3 && "3つ以上選んでください"),
          })),
        ],
      },
      {
        id: "group",
        ...action(
          "グループ化",
          () => groupElements(this._h.editor.deck, ids, `group-${crypto.randomUUID()}`),
          bound
            ? REFUSALS["bound-group"]
            : ids.length < 2
              ? "2つ以上選んでください"
              : !together && "別々のグループの中のものは、グループにできません",
        ),
      },
      {
        id: "ungroup",
        ...action(
          "グループ解除",
          () => ungroupElements(this._h.editor.deck, ids),
          !together || !elements.every((el) => el.type === "group")
            ? "グループを選んでください"
            : elements.map((el) => el.type === "group" && keepsTogether(el)).find((reason) => !!reason),
        ),
      },
    );
    if (elements.length === 2 && together && !bound && elements.every(isConnectionTarget))
      items.push(
        {
          id: "connect",
          ...action("図形を矢印で接続", () => addConnector(this._h.editor.deck, `connector-${crypto.randomUUID()}`, ids[0]!, ids[1]!)),
        },
        {
          id: "connect-auto",
          ...action("自動折れ線で接続", () =>
            addConnector(this._h.editor.deck, `connector-${crypto.randomUUID()}`, ids[0]!, ids[1]!, "auto"),
          ),
        },
      );
    if (single?.type === "shape" && single.pageNumber)
      items.push({
        id: "page-number-to-text",
        ...action("通常の文字に変換", () => [{ type: "setElementProps", elementId: single.id, props: { pageNumber: null } }]),
      });
    if (single?.type === "shape" && single.text && !single.pageNumber)
      items.push({ id: "edit-text", label: "テキストを編集", run: () => this._h.startEditing(single.id) });
    if (single?.type === "image")
      items.push({
        id: "image",
        label: "画像",
        children: [
          { id: "replace-image", label: "画像を差し替え", run: () => this._h.chooseImage(single.id) },
          {
            id: "crop-image",
            label: "切り抜き",
            run: () => {
              this._h.startCropping(single.id);
            },
          },
          { id: "contain-image", ...action("画像全体を表示", () => fitImage(this._h.editor.deck, single.id, "contain")) },
          { id: "cover-image", ...action("枠いっぱいに表示", () => fitImage(this._h.editor.deck, single.id, "cover")) },
        ],
      });
    if (single?.type === "table") {
      const selected = this._h.selectedTable(),
        range = selected?.range,
        cell = single.cells.find((c) => c.id === this._h.model.cells?.focus);
      // One row or column has nothing to be even with, so the whole table is meant.
      const evenOut = (axis: "row" | "column", start: number, span: number) =>
        distributeTableAxis(this._h.editor.deck, single.id, axis, ...(span > 1 ? ([start, span] as const) : []));
      const children: (MenuItem | null)[] = [
        {
          id: "fit-rows",
          ...action("高さを中身に合わせる", () =>
            fitTableRows(
              this._h.editor.deck,
              single.id,
              measureTableCellHeights(themedDeck(this._h.editor.deck, this._h.model.slideId), single, { document: this._h.doc }),
              "fit",
            ),
          ),
        },
        {
          id: "distribute-rows",
          ...action(
            "行の高さを均等に",
            () => evenOut("row", range?.row ?? 0, range?.rowSpan ?? 1),
            single.rows.length < 2 && "行が2つ以上ある表で使えます",
          ),
        },
        {
          id: "distribute-columns",
          ...action(
            "列の幅を均等に",
            () => evenOut("column", range?.column ?? 0, range?.columnSpan ?? 1),
            single.columns.length < 2 && "列が2つ以上ある表で使えます",
          ),
        },
      ];
      if (range && cell) {
        children.push(
          null,
          { id: "edit-cell", label: "セルの文字を編集", run: () => this._h.startEditing(single.id, { cellId: cell.id }) },
          { id: "clear-cells", ...action("セルの内容を消去", () => clearTableCells(this._h.editor.deck, single.id, range)) },
          {
            id: "merge-cells",
            ...action(
              "セルを結合",
              () => mergeTableCells(this._h.editor.deck, single.id, range),
              this._h.selectedCells(single).length < 2 && "2つ以上のセルを選んでください",
            ),
          },
          {
            id: "split-cell",
            ...action(
              "結合を解除",
              () => splitTableCell(this._h.editor.deck, single.id, cell.id),
              cell.rowSpan === 1 && cell.columnSpan === 1 && "結合したセルを選んでください",
            ),
          },
        );
        for (const [axis, label, index, span, count] of [
          ["row", "行", cell.row, cell.rowSpan, single.rows.length],
          ["column", "列", cell.column, cell.columnSpan, single.columns.length],
        ] as const) {
          const full = count >= MAX_AXIS && `${label}は${MAX_AXIS}${label}までです`;
          children.push(
            null,
            {
              id: `${axis}-before`,
              ...action(`${label}を前に追加`, () => changeTableAxis(this._h.editor.deck, single.id, axis, index, "insert"), full),
            },
            {
              id: `${axis}-after`,
              ...action(`${label}を後に追加`, () => changeTableAxis(this._h.editor.deck, single.id, axis, index + span, "insert"), full),
            },
            {
              id: `delete-${axis}`,
              ...action(
                `${label}を削除`,
                () => changeTableAxis(this._h.editor.deck, single.id, axis, index, "delete"),
                count <= 1 && `最後の1${label}は削除できません`,
              ),
            },
          );
        }
      }
      items.push({ id: "table", label: "表・セル", children });
    }
    return items;
  }
}

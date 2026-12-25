// The table of the values of a chart that the person types into. Each cell goes into the chart as it is typed, and what is
// typed in one cell is one step of undo.
import { CHART_LIMITS, type ChartData, isCircularChart } from "@ptica/drawingml/chart";
import { type EditorUiDataAction, type EditorUiDataMenuItem, type EditorUiDataView, KeyTable } from "@ptica/editor-ui";
import {
  canAddColumn,
  canAddRow,
  clearCells,
  type DataCell,
  type DataColumn,
  type DataRange,
  dataCell,
  dataColumns,
  insertRows,
  insertSeries,
  pasteRange,
  readRange,
  removeRows,
  removeSeries,
  seriesAt,
  startsNumber,
  swapRefusal,
  swapRowsAndColumns,
  typeCell,
  type Unreadable,
  writeRange,
} from "./chart-data.ts";

/** The keys of the table besides those of any text and any grid. */
export const gridKeys = new KeyTable({
  next: [{ key: "Tab" }],
  previous: [{ key: "Tab", shift: true }],
  below: [{ key: "Enter" }],
  above: [{ key: "Enter", shift: true }],
  text: [{ key: "F2" }],
});

interface DataGridHost {
  /** Changes the chart of the document. Edits in a row with the same key are one step of undo. */
  edit(change: (chart: ChartData) => ChartData, key?: string): void;
  /** Takes back the edits with this key. */
  cancel(key: string): void;
  say(text: string | undefined): void;
}

interface Place {
  readonly row: number;
  readonly column: number;
}

const UNREADABLE = "数は 1234.5、1,234、12% のように打ちます。";
const TOO_LARGE = "1兆を超える数は使えません。";
/** How many cells a message names. */
const NAMED = 3;
let nextVisit = 0;

export class DataGrid implements Pick<EditorUiDataView, "focus" | "dispose"> {
  readonly #h: DataGridHost;
  readonly #doc: Document;
  readonly #grid: HTMLElement;
  /** The field of the cell that the person is in. */
  readonly #input: HTMLInputElement;
  #chart: ChartData;
  #columns: readonly DataColumn[] = [];
  #rows: { readonly node: HTMLElement; readonly cells: HTMLElement[] }[] = [];
  #active: Place = { row: 1, column: 1 };
  /** The other corner of the selected range. */
  #corner: Place = this.#active;
  /** The arrow keys move in the text of the cell, not between the cells. */
  #inText = false;
  /** The step of undo of what is typed in this cell since the person came to it. */
  #visit: string | undefined;
  /** What the document has in the cell of the field. */
  #known = "";
  #composing = false;
  #dragging = false;
  readonly #listening = new AbortController();

  constructor(host: HTMLElement, chart: ChartData, options: DataGridHost) {
    this.#h = options;
    this.#doc = host.ownerDocument;
    this.#chart = chart;
    this.#grid = this.#node("div", "pg-data-grid", "grid");
    this.#grid.setAttribute("aria-label", "グラフのデータ");
    this.#input = this.#doc.createElement("input");
    this.#input.type = "text";
    this.#input.className = "pg-data-input";
    this.#input.autocomplete = "off";
    this.#input.spellcheck = false;
    const { signal } = this.#listening;
    const listen = <K extends keyof HTMLElementEventMap>(type: K, run: (event: HTMLElementEventMap[K]) => void) =>
      this.#grid.addEventListener(type, run, { signal });
    this.#input.addEventListener("input", () => this.#composing || this.#typed());
    this.#input.addEventListener("compositionstart", () => {
      this.#composing = true;
    });
    this.#input.addEventListener("compositionend", () => {
      this.#composing = false;
      this.#typed();
    });
    this.#input.addEventListener("blur", () => this.#leave());
    listen("keydown", (event) => this.#key(event));
    listen("pointerdown", (event) => this.#press(event));
    listen("click", (event) => this.#tap(event as PointerEvent));
    listen("copy", (event) => this.#copy(event));
    listen("cut", (event) => {
      if (this.#copy(event)) this.#clear();
    });
    listen("paste", (event) => this.#paste(event));
    const view = this.#doc.defaultView!;
    view.addEventListener("pointermove", (event) => this.#dragged(event), { signal });
    view.addEventListener("pointerup", () => this.#endDrag(), { signal });
    view.addEventListener("pointercancel", () => this.#endDrag(), { signal });
    host.append(this.#grid);
    this.#draw();
    this.#place(this.#active);
  }
  dispose(): void {
    this.#leave();
    this.#listening.abort();
  }

  focus(): void {
    this.#input.focus({ preventScroll: true });
    if (!this.#inText) this.#input.select();
  }

  /** Shows the chart that the document has now. */
  update(chart: ChartData): void {
    if (chart === this.#chart) return;
    this.#chart = chart;
    this.#draw();
    const { row, column } = this.#inside(this.#active);
    if (row !== this.#active.row || column !== this.#active.column) {
      const focused = this.#input === this.#doc.activeElement;
      this.#place({ row, column });
      if (focused) this.focus();
      return;
    }
    const { text } = this.#cell(this.#active);
    // Others changed the cell, or the person took a step back. What the person is typing stays otherwise.
    if (text !== this.#known && !this.#composing && !this.#typing) this.#fill();
    this.#known = text;
    this.#name();
  }

  #node<K extends keyof HTMLElementTagNameMap>(tag: K, className: string, role?: string): HTMLElementTagNameMap[K] {
    const node = this.#doc.createElement(tag);
    if (className) node.className = className;
    if (role) node.setAttribute("role", role);
    return node;
  }

  // What the cells show

  #cell({ row, column }: Place): DataCell {
    return dataCell(this.#chart, this.#columns, row, column);
  }
  /** The rows and the columns with those at the edges, which add one. */
  get #size(): { rows: number; columns: number } {
    return {
      rows: this.#chart.categories.length + (canAddRow(this.#chart) ? 2 : 1),
      columns: this.#columns.length + (canAddColumn(this.#chart) ? 1 : 0),
    };
  }
  #inside({ row, column }: Place): Place {
    const { rows, columns } = this.#size;
    return { row: Math.max(0, Math.min(row, rows - 1)), column: Math.max(0, Math.min(column, columns - 1)) };
  }

  #draw(): void {
    this.#columns = dataColumns(this.#chart);
    const { rows, columns } = this.#size;
    this.#grid.style.setProperty("--pg-data-columns", String(columns - 1));
    this.#grid.setAttribute("aria-rowcount", String(rows));
    this.#grid.setAttribute("aria-colcount", String(columns));
    const holder = this.#input.parentElement;
    for (const { node } of this.#rows.splice(rows)) node.remove();
    const added = this.#doc.createDocumentFragment();
    while (this.#rows.length < rows) {
      const node = this.#node("div", "pg-data-row", "row");
      this.#rows.push({ node, cells: [] });
      added.append(node);
    }
    // A pie draws its first series alone.
    const undrawn = isCircularChart(this.#chart.kind) ? 2 : Number.POSITIVE_INFINITY;
    for (const [row, { node, cells }] of this.#rows.entries()) {
      for (const cell of cells.splice(columns)) cell.remove();
      while (cells.length < columns) {
        const column = cells.length;
        const cell = this.#node("div", "pg-data-cell", row === 0 ? "columnheader" : column === 0 ? "rowheader" : "gridcell");
        cells.push(cell);
        node.append(cell);
      }
      for (const [column, node] of cells.entries()) {
        const cell = this.#cell({ row, column });
        if (node !== holder && node.textContent !== cell.text) node.textContent = cell.text;
        const look = [
          ...(cell.automatic || cell.fixed || (column >= undrawn && column < this.#columns.length) ? ["muted"] : []),
          ...(column > 0 ? ["end"] : []),
        ].join(" ");
        if ((node.dataset.look ?? "") !== look) node.dataset.look = look;
      }
    }
    this.#grid.append(added);
    this.#mark();
  }

  /** Shows the selected range and the cell with the field. */
  #mark(): void {
    const { top, left, bottom, right } = this.#range;
    for (const node of this.#grid.querySelectorAll('[aria-selected="true"]')) node.removeAttribute("aria-selected");
    if (this.#several)
      for (const { cells } of this.#rows.slice(top, bottom + 1))
        for (const cell of cells.slice(left, right + 1)) cell.setAttribute("aria-selected", "true");
  }
  get #several(): boolean {
    return this.#corner.row !== this.#active.row || this.#corner.column !== this.#active.column;
  }
  get #range(): DataRange {
    const [a, b] = [this.#active, this.#corner];
    return {
      top: Math.min(a.row, b.row),
      left: Math.min(a.column, b.column),
      bottom: Math.max(a.row, b.row),
      right: Math.max(a.column, b.column),
    };
  }

  /** What a message calls a cell, such as 「売上」の「1月」. */
  #cellName({ row, column }: Place): string {
    const { kind, series } = this.#columns[column] ?? { kind: "value", series: undefined };
    const own = series === undefined ? "新しい系列" : `「${this.#chart.series[series]?.name || `系列${series + 1}`}」`;
    const holds = { category: "項目の名前", x: series === undefined ? "X" : `${own}の X`, size: `${own}の大きさ`, value: own }[kind];
    if (row === 0) return kind === "value" ? `${own}の名前` : holds;
    if (row > this.#chart.categories.length) return `${holds}、新しい項目`;
    const category = this.#columns[0]?.kind === "category" && kind !== "category" ? this.#chart.categories[row - 1] : "";
    return `${holds}、${category ? `「${category}」` : `${row}行目`}`;
  }
  #name(): void {
    this.#input.setAttribute("aria-label", this.#cellName(this.#active));
    this.#input.readOnly = this.#cell(this.#active).fixed === true;
  }

  // The cell that the person is in

  /** Puts the field into a cell. */
  #place(place: Place, corner = place): void {
    const holder = this.#input.parentElement;
    const cell = this.#rows[place.row]!.cells[place.column]!;
    if (holder !== cell) {
      const last = this.#active;
      if (holder) this.#leave();
      this.#input.remove();
      this.#active = place;
      this.#visit = undefined;
      this.#inText = false;
      if (holder?.isConnected) holder.textContent = this.#cell(last).text;
      cell.replaceChildren(this.#input);
      this.#fill();
      this.#name();
    }
    this.#corner = this.#inside(corner);
    this.#mark();
  }
  #fill(): void {
    this.#known = this.#cell(this.#active).text;
    this.#input.value = this.#known;
    this.#input.removeAttribute("aria-invalid");
    if (this.#input === this.#doc.activeElement && !this.#inText) this.#input.select();
  }
  /** Goes to a cell, and scrolls no further than it takes to show it. */
  #go(place: Place, corner?: Place): void {
    this.#place(this.#inside(place), corner);
    this.focus();
    this.#rows[this.#corner.row]!.cells[this.#corner.column]!.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  }

  #typing = false;
  /** The chart follows what is typed. Text that is no number yet, such as a minus, changes nothing. */
  #typed(): void {
    if (this.#several) {
      this.#corner = this.#active;
      this.#mark();
    }
    const { row, column } = this.#active;
    const next = typeCell(this.#chart, row, column, this.#input.value);
    const wrong = typeof next === "string" && !(next === "text" && startsNumber(this.#input.value));
    if (wrong) this.#input.setAttribute("aria-invalid", "true");
    else this.#input.removeAttribute("aria-invalid");
    this.#h.say(wrong ? this.#refusal(next) : undefined);
    if (wrong) this.#takeBack();
    else if (typeof next !== "string" && next !== this.#chart) {
      this.#visit ??= `chart-data-${++nextVisit}`;
      this.#apply((chart) => {
        const typed = typeCell(chart, row, column, this.#input.value);
        return typeof typed === "string" ? chart : typed;
      }, this.#visit);
    }
  }
  #apply(change: (chart: ChartData) => ChartData, key?: string): void {
    this.#typing = true;
    try {
      this.#h.edit(change, key);
    } finally {
      this.#typing = false;
    }
  }
  /** Gives the cell the value back that it had when the person came to it. */
  #takeBack(): void {
    const key = this.#visit;
    if (key === undefined) return;
    this.#visit = undefined;
    this.#typing = true;
    try {
      this.#h.cancel(key);
    } finally {
      this.#typing = false;
    }
  }
  #refusal(why: Unreadable): string {
    return `「${this.#input.value.trim()}」は数として読めません（${this.#cellName(this.#active)}）。${why === "large" ? TOO_LARGE : UNREADABLE}`;
  }
  /** The person leaves the cell. Text that is no number does not stay. */
  #leave(): void {
    if (this.#input.value === this.#known) {
      this.#visit = undefined;
      return;
    }
    const { row, column } = this.#active;
    const next = typeCell(this.#chart, row, column, this.#input.value);
    if (typeof next === "string") {
      this.#h.say(`${this.#refusal(next)}元の値に戻しました。`);
      this.#takeBack();
    }
    this.#visit = undefined;
    this.#fill();
  }

  /** Changes the whole table in one step of undo, and goes to a cell of the result. */
  #change(change: (chart: ChartData) => ChartData, place: Place = this.#active): void {
    this.#visit = undefined;
    this.#h.say(undefined);
    this.#h.edit(change);
    this.#inText = false;
    this.#go(place);
    this.#fill();
  }
  #clear(): void {
    const range = this.#range;
    this.#apply((chart) => clearCells(chart, range));
    this.#visit = undefined;
    this.#fill();
  }

  // Keys

  #key(event: KeyboardEvent): void {
    if (event.isComposing || event.keyCode === 229) return;
    const { key, shiftKey } = event;
    const mod = event.ctrlKey || event.metaKey;
    const take = () => {
      event.preventDefault();
      event.stopPropagation();
    };
    if (mod && !event.altKey && key.toLowerCase() === "z" && !shiftKey && this.#input.value !== this.#known && !this.#visit) {
      // The step back that the person sees is the one of the text that the chart did not take.
      take();
      this.#fill();
      this.#h.say(undefined);
      return;
    }
    if (event.altKey) return;
    const command = gridKeys.find(event);
    if (command === "text") {
      take();
      this.#inText = true;
      this.#input.setSelectionRange(this.#input.value.length, this.#input.value.length);
      return;
    }
    if (this.#several && (key === "Delete" || key === "Backspace")) {
      take();
      this.#clear();
      return;
    }
    if (mod && key.toLowerCase() === "a") {
      if (this.#inText) return;
      take();
      const { rows, columns } = this.#size;
      const last = { row: Math.min(rows - 1, this.#chart.categories.length), column: Math.min(columns, this.#columns.length) - 1 };
      this.#place({ row: 0, column: 0 }, last);
      this.focus();
      return;
    }
    if (command === "below" || command === "above") {
      take();
      this.#go({ ...this.#active, row: this.#active.row + (command === "above" ? -1 : 1) });
      return;
    }
    if (command === "next" || command === "previous") {
      const { rows, columns } = this.#size;
      const index = this.#active.row * columns + this.#active.column + (command === "previous" ? -1 : 1);
      // Past the last cell and before the first one, the focus leaves the table.
      if (index < 0 || index >= rows * columns) return;
      take();
      this.#go({ row: Math.floor(index / columns), column: index % columns });
      return;
    }
    const step = this.#step(key, mod);
    if (!step || (this.#inText && step.along)) return;
    take();
    const from = shiftKey ? this.#corner : this.#active;
    const to = this.#inside({ row: step.row ?? from.row + (step.down ?? 0), column: step.column ?? from.column + (step.right ?? 0) });
    if (shiftKey) this.#go(this.#active, to);
    else this.#go(to);
  }

  /** Where a key goes. along tells the keys that move in a text too. */
  #step(key: string, mod: boolean): { down?: number; right?: number; row?: number; column?: number; along?: boolean } | undefined {
    const { rows, columns } = this.#size;
    const page = Math.max(1, Math.floor((this.#grid.parentElement!.clientHeight || 0) / (this.#rows[0]!.node.offsetHeight || 1)) - 2);
    switch (key) {
      case "ArrowUp":
        return mod ? { row: 0 } : { down: -1 };
      case "ArrowDown":
        return mod ? { row: rows - 1 } : { down: 1 };
      case "ArrowLeft":
        return mod ? { column: 0, along: true } : { right: -1, along: true };
      case "ArrowRight":
        return mod ? { column: columns - 1, along: true } : { right: 1, along: true };
      case "Home":
        return mod ? { row: 0, column: 0 } : { column: 0, along: true };
      case "End":
        return mod ? { row: rows - 1, column: columns - 1 } : { column: columns - 1, along: true };
      case "PageUp":
        return { down: -page };
      case "PageDown":
        return { down: page };
      default:
        return undefined;
    }
  }

  // The pointer

  #placeOf(target: Element | null): Place | undefined {
    const cell = target?.closest<HTMLElement>(".pg-data-cell");
    const row = this.#rows.findIndex(({ node }) => node === cell?.parentElement);
    return cell && row >= 0 ? { row, column: this.#rows[row]!.cells.indexOf(cell) } : undefined;
  }
  #press(event: PointerEvent): void {
    // A finger scrolls the table, and its tap comes as a click.
    if (event.pointerType === "touch") return;
    const place = this.#placeOf(event.target as Element);
    if (!place) return;
    if (event.button !== 0) {
      // The menu is for the range under the pointer, or else for the cell.
      const { top, left, bottom, right } = this.#range;
      if (place.row >= top && place.row <= bottom && place.column >= left && place.column <= right) return;
      event.preventDefault();
      this.#go(place);
      return;
    }
    if (event.shiftKey) {
      event.preventDefault();
      this.#go(this.#active, place);
    } else if (event.target === this.#input && this.#input === this.#doc.activeElement) {
      this.#inText = true;
      this.#place(this.#active);
      return;
    } else {
      event.preventDefault();
      this.#go(place);
    }
    this.#dragging = true;
  }
  #tap(event: PointerEvent): void {
    if (event.pointerType !== "touch" || event.target === this.#input) return;
    const place = this.#placeOf(event.target as Element);
    if (place) this.#go(place);
  }
  #dragged(event: PointerEvent): void {
    if (!this.#dragging) return;
    const place = this.#placeOf(this.#doc.elementFromPoint(event.clientX, event.clientY));
    if (!place || (place.row === this.#corner.row && place.column === this.#corner.column)) return;
    event.preventDefault();
    this.#go(this.#active, place);
  }
  #endDrag(): void {
    this.#dragging = false;
  }

  // The clipboard

  /** Copies a range as a spreadsheet does. The browser copies the text of one cell. */
  #copy(event: ClipboardEvent): boolean {
    if (!this.#several || !event.clipboardData) return false;
    event.preventDefault();
    event.stopPropagation();
    event.clipboardData.setData("text/plain", writeRange(this.#chart, this.#range));
    return true;
  }
  #paste(event: ClipboardEvent): void {
    const text = event.clipboardData?.getData("text/plain") ?? "";
    const range = readRange(text);
    if (range.length === 1 && range[0]!.length === 1 && !text.startsWith('"')) return;
    event.preventDefault();
    event.stopPropagation();
    const { top, left } = this.#range;
    const at = { row: top, column: left };
    const { unread, cut } = pasteRange(this.#chart, range, at);
    this.#change((chart) => pasteRange(chart, range, at).chart, at);
    const named = unread.slice(0, NAMED).map((cell) => `${this.#cellName(cell)}の「${cell.text}」`);
    const more = unread.length > NAMED ? `など${unread.length}か所` : "";
    const over = [
      ...(cut.rows ? [`${CHART_LIMITS.categories}項目を超える${cut.rows}行`] : []),
      ...(cut.columns ? [`${CHART_LIMITS.series}系列を超える${cut.columns}列`] : []),
    ];
    const said = [
      ...(unread.length ? [`${named.join("、")}${more}は数として読めないので、空のセルにしました。`] : []),
      ...(over.length ? [`${over.join("と")}は入りませんでした。`] : []),
    ];
    if (said.length) this.#h.say(said.join(""));
  }

  // The rows and the columns

  get swap(): EditorUiDataAction {
    const reason = swapRefusal(this.#chart);
    return {
      label: "行と列を入れ替える",
      reason:
        reason &&
        { kind: "この種類のグラフは、行と列を入れ替えられません", count: `${CHART_LIMITS.series}項目までのとき入れ替えられます` }[reason],
      run: () => this.#change(swapRowsAndColumns, { row: 1, column: 1 }),
    };
  }

  /** The commands of a table, by the same names. They change as many rows and columns as are selected. */
  rowsAndColumns(): readonly (EditorUiDataMenuItem | null)[] {
    const range = this.#range;
    const { top, left, bottom, right } = range;
    const { categories, series } = this.#chart;
    const rows = Math.max(1, Math.min(bottom, categories.length) - Math.max(top, 1) + 1);
    const columns = Math.max(1, new Set(this.#columns.slice(left, right + 1).flatMap((column) => column.series ?? [])).size);
    const name = (label: string, count: number) => `${count > 1 ? count : ""}${label}`;
    const names = top === 0 ? "1行目は系列の名前です" : undefined;
    const full = categories.length + rows > CHART_LIMITS.categories ? `${CHART_LIMITS.categories}項目まで作れます` : undefined;
    const wide = series.length + columns > CHART_LIMITS.series ? `${CHART_LIMITS.series}系列まで作れます` : undefined;
    const [before, after] = [left > 0 ? seriesAt(this.#chart, left) : undefined, right > 0 ? seriesAt(this.#chart, right) + 1 : 0];
    const add = (index: number) => {
      const next = insertSeries(this.#chart, index, columns);
      const column = dataColumns(next).findIndex(({ kind, series }) => kind === "value" && series === index);
      this.#change((chart) => insertSeries(chart, Math.min(index, chart.series.length), columns), { row: 0, column });
    };
    const addRow = (row: number) =>
      this.#change((chart) => insertRows(chart, Math.min(row, chart.categories.length + 1), rows), { row, column: left });
    const [fewerRows, fewerColumns] = [removeRows(this.#chart, range), removeSeries(this.#chart, range)];
    return [
      { label: name("行を上に追加", rows), icon: "rowAbove", reason: names ?? full, run: () => addRow(top) },
      { label: name("行を下に追加", rows), icon: "rowBelow", reason: full, run: () => addRow(Math.min(bottom, categories.length) + 1) },
      {
        label: name("行を削除", rows),
        icon: "deleteRow",
        reason: fewerRows ? undefined : top > categories.length ? "まだ項目がありません" : bottom === 0 ? names : "最後の1項目は消せません",
        run: () => this.#change((chart) => removeRows(chart, range) ?? chart, { row: Math.max(1, top), column: left }),
      },
      null,
      {
        label: name("列を左に追加", columns),
        icon: "columnLeft",
        reason: before === undefined ? "左端は項目の名前です" : wide,
        run: () => add(before!),
      },
      { label: name("列を右に追加", columns), icon: "columnRight", reason: wide, run: () => add(Math.min(after, series.length)) },
      {
        label: name("列を削除", columns),
        icon: "deleteColumn",
        reason: fewerColumns
          ? undefined
          : left >= this.#columns.length
            ? "まだ系列がありません"
            : right === 0
              ? "左端は項目の名前です"
              : "最後の1系列は消せません",
        run: () => this.#change((chart) => removeSeries(chart, range) ?? chart, { row: top, column: left }),
      },
    ];
  }
}

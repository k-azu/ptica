// @vitest-environment happy-dom

import { chartAutoColor } from "@ptica/drawingml/chart";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it } from "vitest";
import { nextFrame, press } from "../../../tests/fixtures/panel.ts";
import { type ChartElement, createChart } from "./index.ts";

type Data = ChartElement["data"];
let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

const sales = (rest: Partial<Data> = {}): Data => ({
  kind: "bar",
  title: "",
  categories: ["1月", "2月"],
  series: [
    { name: "売上", values: [10, 20], color: chartAutoColor(0) },
    { name: "利益", values: [3, 4], color: chartAutoColor(1) },
  ],
  ...rest,
});
/** An editor with the data of its chart open. */
async function openData(data: Data = sales()) {
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 4000000, 3000000);
  deck.slides.push(
    createSlide("s", [createChart("c", frame, data), createShape("other", "rect", createFrame(6000000, 0, 1000000, 1000000))]),
  );
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  ui.canvas.select(["c"]);
  await nextFrame();
  root.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="データを編集"]')!.click();
  await nextFrame();
  return root;
}
const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
/** Changes the chart as an agent does. */
function others(data: Data): void {
  const { editor } = ui.canvas;
  const operations = [{ type: "setCustomData", elementId: "c", dataVersion: 3, data } as const];
  expect(editor.transact({ label: "AI", operations }).ok).toBe(true);
}
const area = () => document.querySelector<HTMLElement>(".pg-data-area");
const field = () => area()!.querySelector<HTMLInputElement>("input")!;
const note = () => area()!.querySelector('[role="status"]')!.textContent;
const table = () =>
  [...area()!.querySelectorAll('[role="row"]')].map((row) =>
    [...row.children].map((cell) => cell.querySelector("input")?.value ?? cell.textContent),
  );
/** Goes to a cell as a press of the mouse does. */
function goTo(row: number, column: number, init: PointerEventInit = {}): void {
  const cell = area()!.querySelectorAll('[role="row"]')[row]!.children[column]!;
  (cell.querySelector("input") ?? cell).dispatchEvent(
    new PointerEvent("pointerdown", { bubbles: true, cancelable: true, button: 0, ...init }),
  );
  window.dispatchEvent(new PointerEvent("pointerup"));
}
/** Types into the cell, one character after another, in place of what it has. */
function type(text: string): void {
  for (let length = 1; length <= text.length; length++) {
    field().value = text.slice(0, length);
    field().dispatchEvent(new Event("input", { bubbles: true }));
  }
}
const clipboard = (kind: "copy" | "cut" | "paste", text = "") => {
  const event = new Event(kind, { bubbles: true, cancelable: true }) as ClipboardEvent;
  let held = text;
  Object.defineProperty(event, "clipboardData", { value: { getData: () => held, setData: (_: string, data: string) => (held = data) } });
  field().dispatchEvent(event);
  return { taken: event.defaultPrevented, text: held };
};
const action = (label: string) => [...area()!.querySelectorAll("button")].find((button) => button.textContent === label)!;
/** Chooses an item of the menu 行と列. */
function choose(label: string): void {
  action("行と列").click();
  [...document.querySelectorAll<HTMLElement>('.pg-popover [role="menuitem"]')].find((item) => item.textContent === label)!.click();
}

it("opens on the first value, and shows the names, the values and an empty row and column at the edges", async () => {
  await openData();
  expect(document.activeElement).toBe(field());
  expect([field().value, field().getAttribute("aria-label")]).toEqual(["10", "「売上」、「1月」"]);
  expect(table()).toEqual([
    ["", "売上", "利益", ""],
    ["1月", "10", "3", ""],
    ["2月", "20", "4", ""],
    ["", "", "", ""],
  ]);
  const grid = area()!.querySelector('[role="grid"]')!;
  expect([grid.getAttribute("aria-rowcount"), grid.getAttribute("aria-colcount")]).toEqual(["4", "4"]);
  expect([...grid.querySelectorAll('[role="columnheader"]')].map((cell) => cell.textContent)).toEqual(["", "売上", "利益", ""]);
  expect(grid.querySelectorAll('[role="rowheader"]')).toHaveLength(3);
});

it("changes the chart at each key, and takes back what was typed in one cell with one undo", async () => {
  await openData();
  type("42");
  expect(chart().series[0]!.values).toEqual([42, 20]);
  press(field(), "Enter");
  expect(field().getAttribute("aria-label")).toBe("「売上」、「2月」");
  type("1,234");
  expect(chart().series[0]!.values).toEqual([42, 1234]);
  press(field(), "Tab");
  expect(field().getAttribute("aria-label")).toBe("「利益」、「2月」");
  expect(table()[2]).toEqual(["2月", "1234", "4", ""]);
  press(field(), "z", { ctrlKey: true });
  expect(chart().series[0]!.values).toEqual([42, 20]);
  expect(table()[2]).toEqual(["2月", "20", "4", ""]);
  press(field(), "z", { ctrlKey: true });
  expect(chart()).toEqual(sales());
  press(field(), "y", { ctrlKey: true });
  expect(chart().series[0]!.values).toEqual([42, 20]);
});

it("keeps an empty cell empty", async () => {
  await openData();
  field().value = "";
  field().dispatchEvent(new Event("input", { bubbles: true }));
  press(field(), "Enter");
  expect(chart().series[0]!.values).toEqual([null, 20]);
  expect(table()[1]).toEqual(["1月", "", "3", ""]);
});

it("names the cell of text that is no number, and gives the cell its value back", async () => {
  await openData();
  type("12億");
  expect(note()).toBe("「12億」は数として読めません（「売上」、「1月」）。数は 1234.5、1,234、12% のように打ちます。");
  expect(field().getAttribute("aria-invalid")).toBe("true");
  expect(chart()).toEqual(sales());
  press(field(), "Enter");
  expect(note()).toContain("元の値に戻しました。");
  expect(table()[1]).toEqual(["1月", "10", "3", ""]);
  // The start of a number is no mistake yet.
  type("-");
  expect([field().hasAttribute("aria-invalid"), note()]).toEqual([false, ""]);
  type("-5");
  expect(chart().series[0]!.values).toEqual([10, -5]);
  press(field(), "z", { ctrlKey: true });
  expect(chart()).toEqual(sales());
});

it("adds a category or a series when the person types at the edges", async () => {
  await openData();
  goTo(3, 0);
  type("3月");
  expect(chart().categories).toEqual(["1月", "2月", "3月"]);
  expect(table()).toHaveLength(5);
  goTo(0, 3);
  type("費用");
  expect(chart().series.map(({ name }) => name)).toEqual(["売上", "利益", "費用"]);
  press(field(), "Enter");
  type("7");
  expect(chart().series[2]!.values).toEqual([7, null, null]);
});

it("waits for the end of a composition before it changes the chart", async () => {
  await openData();
  goTo(1, 0);
  field().dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  type("しがつ");
  expect(chart().categories[0]).toBe("1月");
  // The keys of the composition do not leave the cell or the table.
  field().dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", isComposing: true, bubbles: true }));
  field().dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", isComposing: true, bubbles: true }));
  field().value = "四月";
  field().dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
  expect(chart().categories[0]).toBe("四月");
  expect(field().getAttribute("aria-label")).toBe("項目の名前、1行目");
});

it("moves between the cells with the keys, and in the text of a cell after F2", async () => {
  await openData();
  const at = () => field().getAttribute("aria-label");
  press(field(), "ArrowRight");
  expect(at()).toBe("「利益」、「1月」");
  press(field(), "ArrowUp");
  expect(at()).toBe("「利益」の名前");
  press(field(), "Home");
  press(field(), "End", { ctrlKey: true });
  expect(at()).toBe("新しい系列、新しい項目");
  // Past the last cell the focus goes on, so the browser has the key.
  expect(press(field(), "Tab").defaultPrevented).toBe(false);
  press(field(), "Home", { ctrlKey: true });
  expect(press(field(), "Tab", { shiftKey: true }).defaultPrevented).toBe(false);
  goTo(1, 1);
  press(field(), "F2");
  expect(press(field(), "ArrowLeft").defaultPrevented).toBe(false);
  press(field(), "ArrowDown");
  expect(at()).toBe("「売上」、「2月」");
});

it("copies, cuts and clears a range, and leaves the text of one cell to the browser", async () => {
  await openData();
  expect(clipboard("copy").taken).toBe(false);
  press(field(), "ArrowDown", { shiftKey: true });
  goTo(2, 2, { shiftKey: true });
  expect(area()!.querySelectorAll('[aria-selected="true"]')).toHaveLength(4);
  expect(clipboard("copy").text).toBe("10\t3\n20\t4");
  expect(clipboard("cut").text).toBe("10\t3\n20\t4");
  expect(chart().series.map(({ values }) => values)).toEqual([
    [null, null],
    [null, null],
  ]);
  press(field(), "z", { ctrlKey: true });
  expect(chart()).toEqual(sales());
  press(field(), "a", { ctrlKey: true });
  expect(clipboard("copy").text).toBe("\t売上\t利益\n1月\t10\t3\n2月\t20\t4");
});

it("pastes a range of a spreadsheet in one step, and names what is no number", async () => {
  await openData();
  expect(clipboard("paste", "5").taken).toBe(false);
  clipboard("paste", "\t売上\t前年比\r\n第1四半期\t¥4,200\t8%\r\n第2四半期\t\tなし\r\n第3四半期\t5,100\t12%\r\n");
  expect(chart()).toMatchObject({
    categories: ["第1四半期", "第2四半期", "第3四半期"],
    series: [
      { name: "売上", values: [4200, null, 5100], color: chartAutoColor(0) },
      { name: "前年比", values: [0.08, null, 0.12], color: chartAutoColor(1) },
    ],
  });
  expect(note()).toBe("「前年比」、「第2四半期」の「なし」は数として読めないので、空のセルにしました。");
  expect(document.activeElement).toBe(field());
  press(field(), "z", { ctrlKey: true });
  expect(chart()).toEqual(sales());
});

it("swaps the rows and the columns, and says why it cannot", async () => {
  await openData();
  action("行と列を入れ替える").click();
  expect(chart()).toMatchObject({ categories: ["売上", "利益"], series: [{ name: "1月" }, { name: "2月" }] });
  ui.canvas.undo();
  others(sales({ kind: "scatter" }));
  const swap = action("行と列を入れ替える");
  expect([swap.getAttribute("aria-disabled"), swap.title]).toEqual(["true", "この種類のグラフは、行と列を入れ替えられません"]);
  swap.click();
  expect(chart().categories).toEqual(["1月", "2月"]);
});

it("adds and removes rows and columns from the menu", async () => {
  await openData();
  choose("行を下に追加");
  expect(chart().categories).toEqual(["1月", "", "2月"]);
  expect(field().getAttribute("aria-label")).toBe("「売上」、2行目");
  choose("行を削除");
  expect(chart()).toEqual(sales());
  choose("列を左に追加");
  expect(chart().series.map(({ name }) => name)).toEqual(["", "売上", "利益"]);
  expect(field().getAttribute("aria-label")).toBe("「系列1」の名前");
  choose("列を削除");
  expect(chart()).toEqual(sales());
  goTo(1, 0);
  goTo(2, 0, { shiftKey: true });
  action("行と列").click();
  // As many as are selected, and never all of them.
  const items = [...document.querySelectorAll<HTMLElement>('.pg-popover [role="menuitem"]')];
  const remove = items.find((item) => item.textContent === "2行を削除")!;
  expect([remove.getAttribute("aria-disabled"), remove.title]).toEqual(["true", "2行を削除（最後の1項目は消せません）"]);
  items.find((item) => item.textContent === "2行を下に追加")!.click();
  expect(chart().categories).toEqual(["1月", "2月", "", ""]);
  goTo(1, 1);
  goTo(1, 2, { shiftKey: true });
  choose("2列を右に追加");
  expect(chart().series.map(({ name }) => name)).toEqual(["売上", "利益", "", ""]);
});

it("follows a change that others make, and keeps what the person is typing", async () => {
  await openData();
  type("1,2");
  const edited = sales();
  edited.series[0]!.values = [1, 20];
  edited.series[1]!.values = [3, 99];
  others(edited);
  expect(field().value).toBe("1,2");
  expect(table()[2]).toEqual(["2月", "20", "99", ""]);
  others(sales());
  expect(field().value).toBe("10");
});

it("closes with Escape, 完了 or another selection, and goes back to the chart", async () => {
  const root = await openData();
  const open = () => root.querySelector<HTMLButtonElement>('.pg-properties [data-section="chart"] button.pg-button')!.click();
  type("42");
  press(field(), "Escape");
  expect([area(), ui.canvas.state.selection]).toEqual([null, ["c"]]);
  expect(chart().series[0]!.values).toEqual([42, 20]);
  expect(root.querySelector(".pg-canvas")!.contains(document.activeElement)).toBe(true);
  await nextFrame();
  open();
  action("完了").click();
  expect([area(), ui.canvas.state.selection]).toEqual([null, ["c"]]);
  open();
  ui.canvas.select(["other"]);
  expect(area()).toBeNull();
});

it("says in the place of a chart why it shows nothing, and only in the editor", async () => {
  await openData(sales({ kind: "pie", series: [{ name: "x", values: [0, null], color: chartAutoColor(0) }] }));
  const notes = () => [...document.querySelectorAll(".pg-empty-note")].map((node) => node.textContent);
  expect(notes()).toEqual(["先頭の系列に0より大きい数がないので、円を描けません。「データを編集」で数を入れてください。"]);
  expect(document.querySelector('.cx-slide [data-element-id="c"]')!.textContent).not.toContain("データを編集");
  type("5");
  expect(notes()).toEqual([]);
});

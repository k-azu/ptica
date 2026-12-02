// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createSlide, createTable, type TableElement } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// Each test redraws the panel several times, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
  localStorage.clear();
});
function setup() {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createTable("table", createFrame(0, 0, 3000000, 1000000), 2, 2)])];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return root;
}
const table = () => ui.canvas.editor.deck.slides[0]!.elements[0] as TableElement;
const border = (cell: string, side: "left" | "top" | "right" | "bottom") =>
  table().cells.find((c) => c.id === `table.${cell}`)!.borders[side];
/** The format panel and the bubble redraw in the frame after a change. */
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
async function change(node: HTMLInputElement | HTMLSelectElement, value: string) {
  node.value = value;
  node.dispatchEvent(new Event("input", { bubbles: true }));
  node.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
}
const panel = (root: ParentNode) => root.querySelector<HTMLElement>(".pg-inspector")!;
const bubble = (root: ParentNode) => root.querySelector<HTMLElement>(".pg-bubble")!;
const control = <T extends HTMLElement = HTMLInputElement>(scope: ParentNode, label: string) =>
  scope.querySelector<T>(`[aria-label="${label}"]`)!;
const target = (scope: ParentNode, label: string) =>
  scope.querySelector<HTMLButtonElement>(`[aria-label="罫線の適用先"] [aria-label="${label}"]`)!;
async function choose(scope: ParentNode, label: string) {
  target(scope, label).click();
  await frame();
}

it("applies a border to the chosen edges of the whole table from the panel", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["table"]);
  await frame();
  expect(panel(root).querySelector(".pg-table-scope")!.textContent).toBe("対象: 表全体（2行×2列）");
  // The header row has a fill and the other cells do not, so both swatches show mixed values.
  expect(control(panel(root), "セル背景").dataset.mixed).toBe("true");
  expect(control(bubble(root), "セルの塗りつぶし色").dataset.mixed).toBe("true");
  // Without a cell selection, cell formatting covers the whole table.
  await change(control(panel(root), "セル背景"), "#112233");
  expect(table().cells.map((c) => c.fill)).toEqual(Array(4).fill({ kind: "solid", color: { kind: "rgb", value: "112233" } }));

  await choose(panel(root), "外枠");
  expect(target(panel(root), "外枠").getAttribute("aria-checked")).toBe("true");
  await change(control(panel(root), "罫線(pt)"), "3");
  for (const [cell, side] of [
    ["r0c0", "top"],
    ["r0c0", "left"],
    ["r1c1", "bottom"],
    ["r1c1", "right"],
  ] as const)
    expect(border(cell, side), `${cell}.${side}`).toMatchObject({ kind: "solid", width: 38100 });
  expect(border("r0c0", "right")).toMatchObject({ kind: "solid", width: 9525 });

  await choose(panel(root), "内側");
  await change(control<HTMLSelectElement>(panel(root), "罫線の線種の値"), "sysDot");
  expect(border("r0c0", "right")).toMatchObject({ dash: "sysDot", width: 9525 });
  expect(border("r0c1", "left")).toMatchObject({ dash: "sysDot" });
  expect(border("r0c0", "top")).toMatchObject({ dash: "solid", width: 38100 });

  // All edges now differ in width and dash, which the fields show as mixed.
  await choose(panel(root), "格子");
  const width = control(panel(root), "罫線(pt)");
  expect([width.value, width.placeholder]).toEqual(["", "混在"]);
  const dash = control(panel(root), "罫線の線種");
  expect(dash.textContent).toBe("混在");
  // The sample of mixed dashes stays empty instead of showing a solid line.
  expect(dash.querySelector("svg path")).toBeNull();
});

it("shares the chosen edges between the bubble and the panel and changes both sides of a shared edge", {
  timeout: HEAVY_TEST_TIMEOUT,
}, async () => {
  const root = setup();
  ui.canvas.startEditing("table", undefined, "table.r0c0");
  ui.canvas.stopEditing();
  ui.canvas.refresh();
  await frame();
  for (const label of ["セルの塗りつぶし色", "罫線の色", "罫線のオプション"]) expect(control(bubble(root), label), label).not.toBeNull();
  // A single cell has no inside edges to choose.
  for (const label of ["内側", "横罫線（内側）", "縦罫線（内側）"]) expect(target(bubble(root), label).disabled, label).toBe(true);

  await choose(bubble(root), "右罫線");
  expect(target(panel(root), "右罫線").getAttribute("aria-checked")).toBe("true");
  await change(control(bubble(root), "罫線の色"), "#445566");
  expect(border("r0c0", "right")).toMatchObject({ color: { kind: "rgb", value: "445566" } });
  expect(border("r0c1", "left")).toMatchObject({ color: { kind: "rgb", value: "445566" } });
  expect(border("r0c0", "top")).toMatchObject({ color: { kind: "theme", value: "dk1" } });

  await change(control(bubble(root), "罫線(pt)"), "0");
  expect([border("r0c0", "right"), border("r0c1", "left")]).toEqual([{ kind: "none" }, { kind: "none" }]);
  expect(border("r0c0", "bottom")).toMatchObject({ kind: "solid" });

  // Arrow keys skip the disabled inside groups: from 外枠 the next choice is 上罫線.
  await choose(panel(root), "外枠");
  target(panel(root), "外枠").focus();
  target(panel(root), "外枠").dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
  await frame();
  expect(target(panel(root), "上罫線").getAttribute("aria-checked")).toBe("true");
  expect(document.activeElement?.getAttribute("aria-label")).toBe("上罫線");

  // Another cell starts again from all edges.
  ui.canvas.startEditing("table", undefined, "table.r1c1");
  ui.canvas.stopEditing();
  ui.canvas.refresh();
  await frame();
  expect(target(panel(root), "格子").getAttribute("aria-checked")).toBe("true");
});

it("widens the first cell to the whole table and leaves only horizontal lines with 罫線なし", {
  timeout: HEAVY_TEST_TIMEOUT,
}, async () => {
  const root = setup();
  // Inserting a table selects its first cell, so the fields say that they format only that cell.
  ui.canvas.startEditing("table", undefined, "table.r0c0");
  ui.canvas.stopEditing();
  ui.canvas.refresh();
  await frame();
  const scope = () => panel(root).querySelector(".pg-table-scope")!;
  expect(scope().textContent).toBe("対象: 選択したセル（1行×1列）表全体を選択");
  scope().querySelector("button")!.click();
  await frame();
  expect(ui.canvas.cellSelection).toBeNull();
  expect(scope().textContent).toBe("対象: 表全体（2行×2列）");

  for (const label of ["縦罫線（内側）", "左罫線", "右罫線"]) {
    await choose(panel(root), label);
    control<HTMLButtonElement>(panel(root), "罫線なし").click();
    await frame();
  }
  expect(table().cells.flatMap((c) => [c.borders.left, c.borders.right])).toEqual(Array(8).fill({ kind: "none" }));
  expect(
    table()
      .cells.flatMap((c) => [c.borders.top, c.borders.bottom])
      .every((b) => b.kind === "solid"),
  ).toBe(true);
});

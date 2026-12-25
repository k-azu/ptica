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
const drawButton = (scope: ParentNode, label: string) =>
  scope.querySelector<HTMLButtonElement>(`[aria-label="罫線の位置"] [aria-label="${label}"]`)!;
async function draw(scope: ParentNode, label: string) {
  drawButton(scope, label).click();
  await frame();
}
const pressed = (scope: ParentNode) =>
  [...scope.querySelectorAll('[aria-label="罫線の位置"] [aria-pressed="true"]')].map((b) => b.getAttribute("aria-label"));
const ALL_TARGETS = ["格子", "外枠", "内側", "横罫線（内側）", "縦罫線（内側）", "上罫線", "下罫線", "左罫線", "右罫線"];
const NONE = { kind: "none" };

it("draws the pen on edges of the whole table and removes a line that is already there", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["table"]);
  await frame();
  // The header row has a fill and the other cells do not, so both swatches show mixed values.
  expect(control(panel(root), "セルの塗りの色").dataset.mixed).toBe("true");
  expect(control(bubble(root), "セルの塗りの色").dataset.mixed).toBe("true");
  // Without a cell selection, cell formatting covers the whole table.
  await change(control(panel(root), "セルの塗りの色"), "#112233");
  expect(table().cells.map((c) => c.fill)).toEqual(Array(4).fill({ kind: "solid", color: { kind: "rgb", value: "112233" } }));

  // The pen starts as the table's own line, which every edge already has.
  const thin = border("r0c0", "top");
  expect(thin).toMatchObject({ kind: "solid", width: 9525, dash: "solid" });
  expect(control(panel(root), "罫線の太さ(pt)").value).toBe("0.75");
  expect(pressed(panel(root))).toEqual(ALL_TARGETS);

  // Pressing an edge that has the pen's line removes it, from both cells that meet there.
  for (const label of ["縦罫線（内側）", "左罫線", "右罫線"]) await draw(panel(root), label);
  expect(table().cells.flatMap((c) => [c.borders.left, c.borders.right])).toEqual(Array(8).fill(NONE));
  expect(table().cells.flatMap((c) => [c.borders.top, c.borders.bottom])).toEqual(Array(8).fill(thin));
  expect(pressed(panel(root))).toEqual(["横罫線（内側）", "上罫線", "下罫線"]);

  // A width the document cannot store stays out of the pen.
  await change(control(panel(root), "罫線の太さ(pt)"), "5000");
  expect(pressed(panel(root))).toEqual(["横罫線（内側）", "上罫線", "下罫線"]);
  expect(panel(root).querySelector(".pg-field-problem")?.textContent).toContain("の範囲で入力してください");

  // Changing the pen changes no border, and the edges no longer have the pen's line.
  const before = table();
  await change(control(panel(root), "罫線の太さ(pt)"), "3");
  await change(control<HTMLSelectElement>(panel(root), "罫線の種類の値"), "sysDot");
  expect(table()).toEqual(before);
  expect(pressed(panel(root))).toEqual([]);

  // Pressing an edge without the pen's line draws it there and keeps the other edges.
  await draw(panel(root), "外枠");
  const thick = { ...thin, width: 38100, dash: "sysDot" };
  for (const [cell, side] of [
    ["r0c0", "top"],
    ["r0c0", "left"],
    ["r1c1", "bottom"],
    ["r1c1", "right"],
  ] as const)
    expect(border(cell, side), `${cell}.${side}`).toEqual(thick);
  expect(border("r0c0", "bottom")).toEqual(thin);
  expect(pressed(panel(root))).toEqual(["外枠", "上罫線", "下罫線", "左罫線", "右罫線"]);
  await draw(panel(root), "外枠");
  expect([border("r0c0", "top"), border("r0c0", "left"), border("r1c1", "bottom")]).toEqual([NONE, NONE, NONE]);

  await draw(panel(root), "罫線なし");
  expect(table().cells.flatMap((c) => Object.values(c.borders))).toEqual(Array(16).fill(NONE));
  expect(pressed(panel(root))).toEqual(["罫線なし"]);
});

it("shares the pen between the bubble and the panel and keeps it for other cells", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.startEditing("table", { cellId: "table.r0c0" });
  ui.canvas.exitMode("text");
  await frame();
  for (const label of ["セルの塗りの色", "罫線の色", "罫線のオプション"]) expect(control(bubble(root), label), label).not.toBeNull();
  // A single cell has no inside edges.
  for (const label of ["内側", "横罫線（内側）", "縦罫線（内側）"]) expect(drawButton(bubble(root), label).disabled, label).toBe(true);

  const before = table();
  await change(control(bubble(root), "罫線の色"), "#445566");
  expect(table()).toEqual(before);
  expect(control(panel(root), "罫線の色").value).toBe("#445566");

  await draw(bubble(root), "右罫線");
  const line = { kind: "solid", color: { kind: "rgb", value: "445566" }, width: 9525, dash: "solid" };
  expect([border("r0c0", "right"), border("r0c1", "left")]).toEqual([line, line]);
  expect(border("r0c0", "top")).toMatchObject({ color: { kind: "theme", value: "dk1" } });
  expect(pressed(panel(root))).toEqual(["右罫線"]);

  // Another cell keeps the pen, as PowerPoint does.
  ui.canvas.startEditing("table", { cellId: "table.r1c1" });
  ui.canvas.exitMode("text");
  await frame();
  expect(control(panel(root), "罫線の色").value).toBe("#445566");
});

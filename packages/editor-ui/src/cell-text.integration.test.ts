// @vitest-environment happy-dom
// The insets and the direction of the text of table cells, in a fold of the section セル.

import { createEmptyDeck, createFrame, createSlide, createTable, type TableElement } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { nextFrame, setField } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

/** The first cell of a table of two has insets that differ by side when own is given. */
async function setup(own?: { left: number; top: number; right: number; bottom: number }) {
  const deck = createEmptyDeck();
  const source = createTable("t", createFrame(0, 0, 4000000, 1000000), 1, 2);
  if (own) source.cells[0]!.text.insets = own;
  deck.slides.push(createSlide("s", [source]));
  ui = new StandardEditor(document.body, { deck });
  const table = () => ui.canvas.editor.deck.slides[0]!.elements[0] as TableElement;
  const select = async (anchor: number, focus: number) => {
    const { cells } = table();
    ui.canvas.selectCells({ tableId: "t", anchor: cells[anchor]!.id, focus: cells[focus]!.id });
    await nextFrame();
  };
  const fold = () => document.querySelector<HTMLDetailsElement>('.pg-inspector [data-section="cell"] details')!;
  const names = () => [...fold().querySelectorAll(".pg-number input")].map((input) => input.getAttribute("aria-label"));
  const field = (label: string) => fold().querySelector<HTMLInputElement>(`[aria-label="${label}"]`)!;
  return { table, select, fold, names, field, insets: () => table().cells.map(({ text }) => text.insets) };
}
const PAIRS = ["横の余白(cm)", "縦の余白(cm)"];
const SIDES = ["左の余白(cm)", "右の余白(cm)", "上の余白(cm)", "下の余白(cm)"];

it("changes the insets of the whole table at once, and gives each side a field on demand", async () => {
  const { fold, names, field, insets } = await setup();
  ui.canvas.select(["t"]);
  await nextFrame();
  const before = insets();
  expect(fold().querySelector("summary")!.textContent).toBe("余白と文字の向き");
  expect(fold().open).toBe(false);
  expect(names()).toEqual(PAIRS);
  await setField(field("横の余白(cm)"), "0.5");
  expect(insets()).toEqual(before.map((own) => ({ ...own, left: 180000, right: 180000 })));
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(insets()).toEqual(before);
  await setField(field("辺ごとに変える"), true);
  await nextFrame();
  expect(names()).toEqual(SIDES);
  await setField(field("上の余白(cm)"), "0.2");
  expect(insets()).toEqual(before.map((own) => ({ ...own, top: 72000 })));
});

it("shows a field for each side when those of a selected cell differ, and says which differ between the cells", async () => {
  const own = { left: 36000, top: 45720, right: 91440, bottom: 45720 };
  const { select, names, field, insets } = await setup(own);
  const [, other] = insets();
  await select(1, 1);
  expect(names()).toEqual(PAIRS);
  await select(0, 1);
  expect(names()).toEqual(SIDES);
  expect(SIDES.map((name) => field(name).placeholder)).toEqual(["混在", "", "", ""]);
  expect(field("辺ごとに変える").disabled).toBe(true);
  await setField(field("下の余白(cm)"), "0.4");
  expect(insets()).toEqual([
    { ...own, bottom: 144000 },
    { ...other, bottom: 144000 },
  ]);
  await setField(field("左の余白(cm)"), "0.1");
  expect(insets().map(({ left }) => left)).toEqual([36000, 36000]);
});

it("turns the text of the selected cells only, also while the text of a cell is edited", async () => {
  const { table, select, field } = await setup();
  await select(0, 1);
  await setField(field("文字の向き"), "eaVert");
  expect(table().cells.map(({ text }) => text.vertical)).toEqual(["eaVert", "eaVert"]);
  ui.canvas.startEditing("t", { cellId: table().cells[1]!.id });
  await nextFrame();
  await setField(field("文字の向き"), "vert270");
  await setField(field("縦の余白(cm)"), "0.3");
  expect(table().cells.map(({ text }) => [text.vertical, text.insets.top])).toEqual([
    ["eaVert", 45720],
    ["vert270", 108000],
  ]);
  expect(ui.canvas.state.mode).toMatchObject({ kind: "text" });
});

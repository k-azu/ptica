// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
function setup(options: Partial<StandardEditorOptions> = {}) {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("text", createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun("本文")])])),
      createShape("rect", "rect", createFrame(0, 1000000, 1000000, 1000000)),
      createShape("line", "line", createFrame(2000000, 2000000, 1000000, 0)),
      createShape("other", "rect", createFrame(4000000, 3000000, 1000000, 500000)),
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, ...options });
  return root;
}
const bubble = (root: ParentNode) => root.querySelector<HTMLElement>(".pg-bubble")!;
const control = <T extends HTMLElement = HTMLInputElement>(root: ParentNode, label: string) =>
  bubble(root).querySelector<T>(`[aria-label="${label}"]`)!;
const element = (id: string) => ui.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === id) as ShapeElement;
/** 書式欄は変更の次のフレームで描き直す。 */
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
async function change(node: HTMLInputElement | HTMLSelectElement, value?: string | boolean) {
  if (typeof value === "boolean") (node as HTMLInputElement).checked = value;
  else if (value !== undefined) node.value = value;
  node.dispatchEvent(new Event("input", { bubbles: true }));
  node.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
}

it("テキストの図形を選ぶと、塗り・線・文字の主要な書式をバブルで変えられる", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["text"]);
  expect(bubble(root).hidden).toBe(false);
  for (const label of ["塗りつぶし色", "枠線の色", "線のオプション", "文字の大きさ(pt)", "文字を太字", "文字の色", "文字の揃え"])
    expect(control(root, label), label).not.toBeNull();
  await change(control(root, "文字を太字"), true);
  expect(element("text").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { bold: true } });
  await change(control(root, "文字の大きさ(pt)"), "32");
  expect(element("text").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { size: 3200 } });
  await change(control(root, "文字に下線"), true);
  expect(element("text").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { underline: "single" } });
  // 描き直した後も、文書の状態をそのまま表示する。
  expect(control(root, "文字を太字").checked).toBe(true);
  expect(control(root, "文字の大きさ(pt)").value).toBe("32");
  bubble(root).querySelector<HTMLButtonElement>('[aria-label="文字の横揃え"] [aria-label="右揃え"]')!.click();
  await frame();
  expect(element("text").text!.paragraphs[0]!.align).toBe("right");
  bubble(root).querySelector<HTMLButtonElement>('[aria-label="文字の縦揃え"] [aria-label="下端揃え"]')!.click();
  await frame();
  expect(element("text").text!.anchor).toBe("bottom");
});

it("takes a font size between whole points, as the format panel does", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["text"]);
  await change(control(root, "文字の大きさ(pt)"), "10.5");
  expect(element("text").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { size: 1050 } });
  // The status line reports no problem with the field.
  expect(ui.canvas.view.layout.status.hasAttribute("data-error")).toBe(false);
});

it("塗りと枠線の色、色なし、線のオプションをバブルから変える", async () => {
  const root = setup();
  ui.canvas.select(["rect"]);
  expect(control(root, "文字の大きさ(pt)")).toBeNull();
  await change(control(root, "塗りつぶし色"), "#112233");
  expect(element("rect").fill).toEqual({ kind: "solid", color: { kind: "rgb", value: "112233" } });
  // 色の選択パネルの「塗りなし」で、塗りを外す。
  control(root, "塗りつぶし色").click();
  root.querySelector<HTMLButtonElement>(".pg-color-picker .pg-color-none")!.click();
  await frame();
  expect(element("rect").fill).toEqual({ kind: "none" });
  expect(control(root, "塗りつぶし色").dataset.empty).toBe("true");
  // 色を選び直すと、色なしの印は消える。
  await change(control(root, "塗りつぶし色"), "#223344");
  expect(element("rect").fill).toMatchObject({ kind: "solid" });
  expect(control(root, "塗りつぶし色").dataset.empty).toBeUndefined();
  await change(control(root, "枠線の色"), "#445566");
  expect(element("rect").line).toMatchObject({ kind: "solid", color: { kind: "rgb", value: "445566" }, width: 12700 });
  await change(control(root, "線の太さ(pt)"), "3");
  expect(element("rect").line).toMatchObject({ kind: "solid", color: { kind: "rgb", value: "445566" }, width: 38100 });
  await change(control<HTMLSelectElement>(root, "線の種類の値"), "dash");
  expect(element("rect").line).toMatchObject({ dash: "dash", width: 38100 });
  // 図形の線端はサイドパネルだけで扱い、バブルには線の図形でだけ出す。
  expect(control(root, "線の始点")).toBeNull();
  await change(control(root, "線を表示しない"), true);
  expect(element("rect").line).toEqual({ kind: "none" });
});

it("線の図形では塗りを出さず、線端を選べる", async () => {
  const root = setup();
  ui.canvas.select(["line"]);
  expect(control(root, "塗りつぶし色")).toBeNull();
  await change(control<HTMLSelectElement>(root, "線の終点の値"), "triangle");
  expect(element("line").line).toMatchObject({ tailEnd: { type: "triangle" } });
});

it("矢印の幅と長さを両端で個別に設定し、PPTX往復でも保持する", async () => {
  const root = setup();
  ui.canvas.select(["line"]);
  expect(control(root, "線の終点のサイズ")).toBeNull();
  await change(control<HTMLSelectElement>(root, "線の終点の値"), "triangle");
  const tail = control<HTMLSelectElement>(root, "線の終点のサイズの値");
  expect(tail.options).toHaveLength(9);
  expect(tail.value).toBe("med-med");
  await change(tail, "lg-sm");
  await change(control<HTMLSelectElement>(root, "線の始点の値"), "arrow");
  const inspector = root.querySelector(".pg-inspector")!;
  await change(inspector.querySelector<HTMLSelectElement>('[aria-label="始点の矢印のサイズの値"]')!, "sm-lg");
  const expected = { headEnd: { type: "arrow", width: "sm", length: "lg" }, tailEnd: { type: "triangle", width: "lg", length: "sm" } };
  expect(element("line").line).toMatchObject(expected);
  expect(control<HTMLSelectElement>(root, "線の始点のサイズの値").value).toBe("sm-lg");
  const reopened = importPptx((await exportPptx(ui.canvas.editor.deck)).data);
  expect(reopened.deck.slides[0]!.elements[2]).toMatchObject({ line: expected });
});

it("複数選択やプレビュー中はバブルを出さず、オプションで無効にできる", () => {
  let root = setup();
  ui.canvas.select(["rect", "other"]);
  expect(bubble(root).hidden).toBe(true);
  ui.canvas.select([]);
  expect(bubble(root).hidden).toBe(true);
  ui.dispose();
  document.body.replaceChildren();
  root = setup({ selectionBubble: false });
  ui.canvas.select(["rect"]);
  expect(bubble(root).hidden).toBe(true);
  expect(bubble(root).childElementCount).toBe(0);
});

it("配置のアイコンで、1個はスライドに、複数は選択要素どうしで揃える", async () => {
  const root = setup();
  const action = (label: string) => root.querySelector<HTMLButtonElement>(`.pg-inspector button[aria-label="${label}"]`)!;
  ui.canvas.select(["other"]);
  expect(action("左右に等間隔")).toBeNull();
  action("スライドの右端に揃える").click();
  expect(element("other").frame.x).toBe(ui.canvas.editor.deck.slideSize.cx - 1000000);
  ui.canvas.select(["rect", "other"]);
  action("上端に揃える").click();
  expect(element("other").frame.y).toBe(1000000);
  ui.canvas.select(["rect", "line", "other"]);
  expect(action("左右に等間隔")).not.toBeNull();
});

it("位置とサイズ・余白は短い記号で並べても、正式な名前で操作できる", () => {
  const root = setup();
  ui.canvas.select(["text"]);
  const inspector = root.querySelector(".pg-inspector")!;
  const x = inspector.querySelector<HTMLInputElement>('[aria-label="位置X(cm)"]')!;
  expect(x.closest("label")!.querySelector(".pg-field-prefix")!.textContent).toBe("X");
  expect(x.closest("label")!.title).toBe("位置X(cm)");
  const box = inspector.querySelector('[role="group"][aria-label="テキストの余白(pt)"]')!;
  expect([...box.querySelectorAll("input")].map((input) => input.getAttribute("aria-label"))).toEqual([
    "上余白(pt)",
    "左余白(pt)",
    "右余白(pt)",
    "下余白(pt)",
  ]);
  expect(inspector.querySelector('.pg-toggle [aria-label="太字"]')).not.toBeNull();
  expect(inspector.querySelector('.pg-toggle [aria-label="左右反転"]')).not.toBeNull();
});

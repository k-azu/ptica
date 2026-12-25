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
  type Fill,
  pageNumberElement,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { afterEach, expect, it } from "vitest";
import { chooseFillKind, colorPickers, nextFrame, openPopover, press, setField, setOpacity } from "../../../tests/fixtures/panel.ts";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";
import { textBoxFields } from "./text-box-properties.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
function setup(office = false) {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 3 }, (_, i) =>
    createSlide(`s${i}`, [
      createTextBox(`t${i}`, createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun("本文")])])),
      createShape(`r${i}`, "rect", createFrame(0, 1000000, 1000000, 1000000)),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck,
    ...(office && { sdk: createEditorSdk(officeRenderExtension) }),
  });
  return root;
}
/** A field of the panel or of the innermost popover, which lies over it. */
const field = <T extends HTMLElement = HTMLInputElement>(root: ParentNode, label: string) => {
  const places = [...colorPickers().reverse(), root.querySelector<HTMLElement>(".pg-inspector")!];
  return places.map((place) => place.querySelector<T>(`[aria-label="${label}"]`)).find(Boolean) ?? null!;
};
const change = (root: ParentNode, label: string, value: string | boolean) => setField(field(root, label), value);
const button = (root: ParentNode, label: string) =>
  [...root.querySelectorAll<HTMLButtonElement>(".pg-inspector button, .pg-color-picker button")].find(
    (b) => b.textContent === label || b.getAttribute("aria-label") === label,
  )!;
/** Presses the bar of a gradient at a place, with a width of its own since happy-dom has no layout. */
async function clickTrack(root: ParentNode, percent: number) {
  const track = root.querySelector<HTMLElement>(".pg-gradient-track")!;
  track.getBoundingClientRect = () => ({ left: 0, top: 0, width: 200, height: 20 }) as DOMRect;
  track.dispatchEvent(new MouseEvent("click", { bubbles: true, clientX: percent * 2 }));
  await nextFrame();
}
/** Selects a stop by the focus, as Tab does. */
const pickStop = (root: ParentNode, index: number) => root.querySelectorAll<HTMLElement>(".pg-gradient-stop")[index]!.focus();

it("gives a shape a gradient, changes, adds and removes its stops, and undoes all of it", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const fill = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill;
  const original = fill();
  await chooseFillKind(field(root, "塗りの色"), "グラデーション");
  expect(fill()).toMatchObject({ kind: "gradient", angle: 0, scaled: true });
  await change(root, "グラデーションの角度(度)", "-45");
  await setOpacity(field(root, "分岐点の色"), "37.125");
  pickStop(root, 1);
  await change(root, "分岐点の色", "#12ab34");
  const edited = fill();
  expect(edited).toMatchObject({
    kind: "gradient",
    angle: 18900000,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1", alpha: 37125 } },
      { position: 100000, color: { kind: "rgb", value: "12AB34" } },
    ],
  });
  button(root, "色を追加").click();
  await nextFrame();
  await change(root, "分岐点の位置(%)", "75");
  expect(fill()).toMatchObject({ stops: [{ position: 0 }, { position: 75000 }, { position: 100000 }] });
  const beforeInvalid = fill();
  await change(root, "分岐点の位置(%)", "101");
  expect(fill()).toEqual(beforeInvalid);
  await change(root, "分岐点の位置(%)", "75");
  button(root, "色を削除").click();
  await nextFrame();
  expect(fill()).toEqual(edited);
  expect(button(root, "色を削除")).toBeUndefined();
  await chooseFillKind(field(root, "塗りの色"), "単色");
  expect(fill()).toEqual({ kind: "solid", color: { kind: "theme", value: "accent1", alpha: 37125 } });
  ui.canvas.undo();
  await nextFrame();
  expect(fill()).toEqual(edited);
  while (ui.canvas.editor.canUndo) ui.canvas.undo();
  expect(fill()).toEqual(original);
});

it("changes a fill to a circular gradient and a pattern, edits them, and goes back to one color with the color it had", {
  timeout: HEAVY_TEST_TIMEOUT,
}, async () => {
  const root = setup(true);
  ui.canvas.select(["r0"]);
  const fill = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill;
  const original = fill();
  await chooseFillKind(field(root, "塗りの色"), "グラデーション");
  await change(root, "グラデーションの形", "circle");
  expect(fill()).toMatchObject({
    kind: "gradient",
    path: { kind: "circle", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
  });
  expect(field(root, "グラデーションの角度(度)")).toBeNull();
  await change(root, "グラデーションの形", "rect");
  expect(fill()).toMatchObject({ kind: "gradient", path: { kind: "rect" } });
  button(root, "中心: 右下").click();
  await nextFrame();
  expect(fill()).toMatchObject({ path: { kind: "rect", focus: { left: 100000, top: 100000, right: 0, bottom: 0 } } });
  expect(button(root, "中心: 右下").getAttribute("aria-checked")).toBe("true");
  await change(root, "グラデーションの形", "shape");
  expect(fill()).toMatchObject({ path: { kind: "shape", focus: { left: 100000 } } });
  await change(root, "グラデーションの形", "linear");
  expect(fill()).toMatchObject({ kind: "gradient" });
  expect("path" in fill()).toBe(false);
  await chooseFillKind(field(root, "塗りの色"), "柄");
  expect(fill()).toMatchObject({ kind: "pattern", preset: "pct50" });
  button(root, "市松（小）").click();
  await nextFrame();
  await change(root, "地の色", "#12ab34");
  expect(fill()).toMatchObject({ kind: "pattern", preset: "smCheck", background: { kind: "rgb", value: "12AB34" } });
  const pattern = fill();
  await chooseFillKind(field(root, "塗りの色"), "単色");
  expect(fill()).toEqual({ kind: "solid", color: pattern.kind === "pattern" ? pattern.foreground : undefined });
  ui.canvas.undo();
  await nextFrame();
  expect(fill()).toEqual(pattern);
  while (ui.canvas.editor.canUndo) ui.canvas.undo();
  expect(fill()).toEqual(original);
});

it("adds a stop between two colors where the bar is pressed, and stays on the same stop through a redraw and a new order", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const fill = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill as Extract<Fill, { kind: "gradient" }>;
  await chooseFillKind(field(root, "塗りの色"), "グラデーション");
  await change(root, "分岐点の色", "#000000");
  pickStop(root, 1);
  await change(root, "分岐点の色", "#ffffff");
  await clickTrack(root, 25);
  expect(fill().stops).toMatchObject([{ position: 0 }, { position: 25000, color: { kind: "rgb", value: "404040" } }, { position: 100000 }]);
  expect(field(root, "分岐点の位置(%)").value).toBe("25");
  // A stop that passes another one stays the one that is edited.
  pickStop(root, 0);
  await change(root, "分岐点の位置(%)", "40");
  expect(fill().stops.map((stop) => stop.position)).toEqual([25000, 40000, 100000]);
  expect(field(root, "分岐点の位置(%)").value).toBe("40");
  await setOpacity(field(root, "分岐点の色"), "50");
  expect(fill().stops[1]).toMatchObject({ position: 40000, color: { value: "000000", alpha: 50000 } });
  button(root, "色を逆に").click();
  await nextFrame();
  expect(fill().stops.map((stop) => stop.position)).toEqual([0, 60000, 75000]);
  expect(field(root, "分岐点の位置(%)").value).toBe("60");
  // Another selection closes the popover, and starts again at the first stop.
  ui.canvas.select(["t0"]);
  await nextFrame();
  expect(colorPickers()).toEqual([]);
  ui.canvas.select(["r0"]);
  await nextFrame();
  openPopover(field(root, "塗りの色"));
  expect(field(root, "分岐点の位置(%)").value).toBe("0");
});

it("moves a stop by the arrow keys and removes it by Delete, and leaves the shape alone", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const element = () => ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement;
  await chooseFillKind(field(root, "塗りの色"), "グラデーション");
  button(root, "色を追加").click();
  await nextFrame();
  const frameBefore = element().frame;
  pickStop(root, 1);
  const key = async (name: string, shiftKey = false) => {
    press(root.querySelector(`[aria-label="選択中の分岐点"]`)!, name, { shiftKey });
    await nextFrame();
  };
  await key("ArrowRight");
  await key("ArrowRight", true);
  expect(element().fill).toMatchObject({ stops: [{ position: 0 }, { position: 61000 }, { position: 100000 }] });
  await key("Delete");
  expect(element().fill).toMatchObject({ stops: [{ position: 0 }, { position: 100000 }] });
  expect(element().frame).toEqual(frameBefore);
  expect(ui.canvas.editor.drawingDeck().slides[0]!.elements).toHaveLength(2);
});

it("adds stops to the background of the slide and to several shapes at once", async () => {
  const root = setup();
  ui.showSlideSettings();
  await nextFrame();
  await chooseFillKind(field(root, "背景の色"), "グラデーション");
  await clickTrack(root, 30);
  expect(ui.canvas.editor.drawingDeck().slides[0]!.background).toMatchObject({
    stops: [{ position: 0 }, { position: 30000 }, { position: 100000 }],
  });
  ui.canvas.select(["r0", "t0"]);
  await nextFrame();
  await chooseFillKind(field(root, "塗りの色"), "グラデーション");
  await clickTrack(root, 60);
  for (const element of ui.canvas.editor.drawingDeck().slides[0]!.elements)
    expect((element as ShapeElement).fill).toMatchObject({ stops: [{ position: 0 }, { position: 60000 }, { position: 100000 }] });
});

it("marks none of the nine centers for an imported one, and keeps it through another change", async () => {
  const root = setup(true);
  ui.canvas.select(["r0"]);
  const focus = { left: 12000, top: 34000, right: 56000, bottom: 7000 };
  const gradient: Fill = {
    kind: "gradient",
    angle: 0,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "rgb", value: "000000" } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
    ],
    path: { kind: "circle", focus },
  };
  // The operations hold values for drawing, and go back to those that the document stores.
  const operations = ui.canvas.editor.storeDrawingOperations([{ type: "setElementProps", elementId: "r0", props: { fill: gradient } }]);
  expect(ui.canvas.editor.transact({ operations }).ok).toBe(true);
  await nextFrame();
  const picker = openPopover(field(root, "塗りの色"));
  expect(picker.querySelectorAll('[aria-label="中心の位置"] [role="radio"]')).toHaveLength(9);
  expect(picker.querySelectorAll('[aria-label="中心の位置"] [aria-checked="true"]')).toHaveLength(0);
  await change(root, "グラデーションの形", "rect");
  await setOpacity(field(root, "分岐点の色"), "50");
  expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill).toMatchObject({ path: { kind: "rect", focus } });
});

it("keeps the stops of a gradient through a change of another setting", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  await chooseFillKind(field(root, "塗りの色"), "グラデーション");
  const before = (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill;
  await change(root, "横幅(cm)", "4");
  expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill).toEqual(before);
});

it("sets the page numbers of the whole document in 文書, and whether this slide shows its number in the slide", async () => {
  const root = setup();
  // Without numbers in the document, the slide only leads there.
  ui.showSlideSettings();
  expect(field(root, "ページ番号")).toBeNull();
  button(root, "ページ番号を設定").click();
  expect(ui.inspectorScope).toBe("document");
  expect(root.querySelector("dialog[open]")).toBeNull();
  await change(root, "ページ番号を付ける", true);
  expect(ui.canvas.editor.deck.pageNumbering).toEqual({ enabled: true, start: 1 });
  await change(root, "1枚目の番号", "0");
  expect(ui.canvas.editor.deck.pageNumbering?.start).toBe(0);
  ui.canvas.selectSlide(1);
  ui.showScope("slide");
  expect(field(root, "ページ番号").closest("label")!.title).toBe("番号: 1");
  await change(root, "ページ番号", false);
  expect(pageNumberElement(ui.canvas.editor.drawingDeck().slides[1]!)!.pageNumber?.visible).toBe(false);
  ui.showSlideSettings("page-numbering");
  const section = () => root.querySelector('[data-section="page-numbering"]')!.textContent;
  expect(section()).toContain("1枚目: 0 / 2枚目: なし / 3枚目: 2");
  const cover = () => pageNumberElement(ui.canvas.editor.drawingDeck().slides[0]!)!.pageNumber?.visible;
  await change(root, "表紙の番号を隠す", true);
  expect([cover(), ui.canvas.editor.deck.pageNumbering?.start]).toEqual([false, 0]);
  expect(section()).toContain("1枚目: なし");
  await change(root, "表紙の番号を隠す", false);
  expect(cover()).toBe(true);
});

it("shows whether the slide shows its number when the number is selected", async () => {
  const root = setup();
  ui.showSlideSettings("page-numbering");
  await change(root, "ページ番号を付ける", true);
  ui.canvas.select([pageNumberElement(ui.canvas.editor.drawingDeck().slides[0]!)!.id]);
  expect(root.querySelector(".pg-inspector .pg-section")!.getAttribute("data-section")).toBe("page-number");
  expect(field(root, "ページ番号").checked).toBe(true);
});

it("goes by the path from an element to the slide with its background and to the document with its colors", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const scopes = () => [...root.querySelectorAll<HTMLButtonElement>(".pg-scope-bar button")].map((b) => b.textContent);
  expect(scopes()).toEqual(["文書", "スライド1", "図形"]);
  root.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="slide"]')!.click();
  expect(ui.inspectorScope).toBe("slide");
  expect(ui.canvas.editor.drawingDeck().slides[0]!.background).toBeDefined();
  expect(field(root, "背景の色")).not.toBeNull();
  expect(field(root, "アクセント 1")).toBeNull();
  root.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')!.click();
  expect(scopes()).toEqual(["文書", "スライド1"]);
  await change(root, "アクセント 1", "#123456");
  expect(ui.canvas.editor.deck.theme.colors.accent1).toBe("123456");
  // Selecting an element leaves the document for it.
  ui.canvas.select(["r0"]);
  expect(ui.inspectorScope).toBe("element");
});

it("sets and takes away the strike-through, superscript, spacing and link of text", async () => {
  const root = setup();
  ui.canvas.select(["t0"]);
  await change(root, "取り消し線", true);
  root.querySelector<HTMLElement>('.pg-properties [aria-label="上付き"]')!.click();
  await nextFrame();
  await change(root, "文字の間隔(pt)", "-1.5");
  await change(root, "リンク(URL)", "https://example.com/");
  const style = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style;
  expect(style()).toMatchObject({ strike: true, baseline: 30000, characterSpacing: -150, link: { url: "https://example.com/" } });
  await change(root, "リンク(URL)", "");
  expect(style().link).toBeUndefined();
});

it("turns and flips a shape, and changes the insets of a text box", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  await change(root, "回転(度)", "-90");
  await change(root, "左右に反転", true);
  const shape = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).frame;
  expect(shape()).toMatchObject({ rot: 270 * 60000, flipH: true, flipV: false });
  ui.canvas.select(["t0"]);
  const insets = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).text!.insets;
  const { top, bottom } = insets();
  await change(root, "横の余白(cm)", "0.5");
  expect(insets()).toEqual({ left: 180000, top, right: 180000, bottom });
});

it("has a field for each side of the text on request, and always while the two sides of a pair differ", async () => {
  const root = setup();
  ui.canvas.select(["t0"]);
  const labels = () =>
    [...root.querySelectorAll('.pg-properties [data-section="text-box"] .pg-number input')].map((input) =>
      input.getAttribute("aria-label"),
    );
  const insets = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).text!.insets;
  expect(labels()).toEqual(["横の余白(cm)", "縦の余白(cm)"]);
  await change(root, "辺ごとに変える", true);
  expect(labels()).toEqual(["左の余白(cm)", "右の余白(cm)", "上の余白(cm)", "下の余白(cm)"]);
  await change(root, "辺ごとに変える", false);
  expect(labels()).toHaveLength(2);
  await change(root, "辺ごとに変える", true);
  const before = insets();
  await change(root, "左の余白(cm)", "1");
  // The others keep their exact values, which two digits of a cm cannot say.
  expect(insets()).toEqual({ ...before, left: 360000 });
  ui.canvas.select([]);
  ui.canvas.select(["t0"]);
  expect(labels()).toHaveLength(4);
  expect(field<HTMLInputElement>(root, "辺ごとに変える")).toMatchObject({ checked: true, disabled: true });
});

it("tells how much of the size is left of text that shrinks to fit", () => {
  const note = (fontScale: number) => {
    const text = createTextBody([], { autofit: { kind: "shrinkText", fontScale } });
    const host = document.createElement("div");
    textBoxFields(host, createTextBox("t", createFrame(0, 0, 1, 1), text), () => {}, { eachSide: false, setEachSide: () => {} });
    expect(host.querySelector<HTMLSelectElement>('[aria-label="自動調整"]')!.selectedOptions[0]!.textContent).toBe("はみ出す文字を縮める");
    return host.querySelector(".pg-field-note")?.textContent;
  };
  expect([note(80000), note(100000)]).toEqual(["今は 80 %", undefined]);
});

it("changes the alternative text, and has no field for the name, which nothing on the screen shows", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  expect(field(root, "名前")).toBeNull();
  await change(root, "代替テキスト", "重要な数値を囲む枠");
  expect(ui.canvas.editor.drawingDeck().slides[0]!.elements[1]).toMatchObject({ description: "重要な数値を囲む枠" });
});

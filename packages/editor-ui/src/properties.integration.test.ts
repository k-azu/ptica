// @vitest-environment happy-dom

import { officeExtension } from "@ptica/extension-office";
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
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
function setup(drawingProfile: "basic" | "office" = "basic") {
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
    ...(drawingProfile === "office" && { sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }) }),
  });
  return root;
}
const field = <T extends HTMLElement = HTMLInputElement>(root: ParentNode, label: string) =>
  root.querySelector<T>(`.pg-inspector [aria-label="${label}"]`)!;
/** パネルは変更の次のフレームで描き直す。 */
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
async function change(root: ParentNode, label: string, value: string | boolean) {
  const node = field(root, label);
  if (typeof value === "boolean") (node as HTMLInputElement).checked = value;
  else (node as HTMLInputElement).value = value;
  node.dispatchEvent(new Event("input", { bubbles: true }));
  node.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
}
/** 色のパネルを開いて不透明度を入力し、閉じる。 */
async function setOpacity(root: ParentNode, label: string, value: string) {
  field(root, label).click();
  const node = document.querySelector<HTMLInputElement>('.pg-color-picker [aria-label="不透明度(%)"]')!;
  node.value = value;
  node.dispatchEvent(new Event("change", { bubbles: true }));
  node.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  await frame();
}
const button = (root: ParentNode, label: string) =>
  [...root.querySelectorAll<HTMLButtonElement>(".pg-inspector button")].find(
    (b) => b.textContent === label || b.getAttribute("aria-label") === label,
  )!;
/** 帯の幅を固定して、帯の割合の位置を押す。 */
async function clickTrack(root: ParentNode, percent: number) {
  const track = root.querySelector<HTMLElement>(".pg-gradient-track")!;
  track.getBoundingClientRect = () => ({ left: 0, top: 0, width: 200, height: 20 }) as DOMRect;
  track.dispatchEvent(new MouseEvent("click", { bubbles: true, clientX: percent * 2 }));
  await frame();
}
/** 帯のつまみを選ぶ。Tabで移ったときと同じくフォーカスで選択が変わる。 */
const pickStop = (root: ParentNode, index: number) => root.querySelectorAll<HTMLElement>(".pg-gradient-stop")[index]!.focus();

it("図形の線形グラデーションを設定し分岐点を編集・追加・削除・Undoできる", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const fill = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill;
  const original = fill();
  await change(root, "塗りの種類", "gradient");
  expect(fill()).toMatchObject({ kind: "gradient", angle: 0, scaled: true });
  await change(root, "グラデーションの角度(度)", "-45");
  await change(root, "図形の縦横比に合わせる", false);
  await setOpacity(root, "分岐点の色", "37.125");
  pickStop(root, 1);
  await change(root, "分岐点の色", "#12ab34");
  const edited = fill();
  expect(edited).toMatchObject({
    kind: "gradient",
    angle: 18900000,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1", alpha: 37125 } },
      { position: 100000, color: { kind: "rgb", value: "12AB34" } },
    ],
  });
  button(root, "分岐点を追加").click();
  await frame();
  await change(root, "分岐点の位置(%)", "75");
  expect(fill()).toMatchObject({ stops: [{ position: 0 }, { position: 75000 }, { position: 100000 }] });
  const beforeInvalid = fill();
  await change(root, "分岐点の位置(%)", "101");
  expect(fill()).toEqual(beforeInvalid);
  await change(root, "分岐点の位置(%)", "75");
  button(root, "分岐点を削除").click();
  await frame();
  expect(fill()).toEqual(edited);
  expect(button(root, "分岐点を削除")).toBeUndefined();
  await change(root, "塗りの種類", "solid");
  expect(fill()).toEqual({ kind: "solid", color: { kind: "theme", value: "accent1", alpha: 37125 } });
  ui.canvas.undo();
  await frame();
  expect(fill()).toEqual(edited);
  while (ui.canvas.editor.canUndo) ui.canvas.undo();
  expect(fill()).toEqual(original);
});

it("塗りを円形グラデーション・柄へ切り替え、形・柄・色を編集し、元の色を引き継いで単色へ戻せる", {
  timeout: HEAVY_TEST_TIMEOUT,
}, async () => {
  const root = setup("office");
  ui.canvas.select(["r0"]);
  const fill = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill;
  const original = fill();
  await change(root, "塗りの種類", "gradient");
  await change(root, "グラデーションの形", "circle");
  expect(fill()).toMatchObject({
    kind: "gradient",
    path: { kind: "circle", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
  });
  expect(field(root, "グラデーションの角度(度)")).toBeNull();
  await change(root, "グラデーションの形", "rect");
  expect(fill()).toMatchObject({ kind: "gradient", path: { kind: "rect" } });
  button(root, "焦点: 右下").click();
  await frame();
  expect(fill()).toMatchObject({ path: { kind: "rect", focus: { left: 100000, top: 100000, right: 0, bottom: 0 } } });
  expect(button(root, "焦点: 右下").getAttribute("aria-pressed")).toBe("true");
  await change(root, "グラデーションの形", "shape");
  expect(fill()).toMatchObject({ path: { kind: "shape", focus: { left: 100000 } } });
  await change(root, "グラデーションの形", "linear");
  expect(fill()).toMatchObject({ kind: "gradient" });
  expect("path" in fill()).toBe(false);
  await change(root, "塗りの種類", "pattern");
  expect(fill()).toMatchObject({ kind: "pattern", preset: "pct50" });
  await change(root, "柄", "smCheck");
  await change(root, "背景の色", "#12ab34");
  expect(fill()).toMatchObject({ kind: "pattern", preset: "smCheck", background: { kind: "rgb", value: "12AB34" } });
  const pattern = fill();
  await change(root, "塗りの種類", "solid");
  expect(fill()).toEqual({ kind: "solid", color: pattern.kind === "pattern" ? pattern.foreground : undefined });
  ui.canvas.undo();
  await frame();
  expect(fill()).toEqual(pattern);
  while (ui.canvas.editor.canUndo) ui.canvas.undo();
  expect(fill()).toEqual(original);
});

it("帯のクリックで補間色の分岐点を足して選び、選択は描き直しと並べ替えの後も同じ分岐点に残る", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const fill = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill as Extract<Fill, { kind: "gradient" }>;
  await change(root, "塗りの種類", "gradient");
  await change(root, "分岐点の色", "#000000");
  pickStop(root, 1);
  await change(root, "分岐点の色", "#ffffff");
  await clickTrack(root, 25);
  expect(fill().stops).toMatchObject([{ position: 0 }, { position: 25000, color: { kind: "rgb", value: "404040" } }, { position: 100000 }]);
  expect(field(root, "分岐点の位置(%)").value).toBe("25");
  // 右端を追い越しても、編集を続ける対象は同じ分岐点のまま。
  pickStop(root, 0);
  await change(root, "分岐点の位置(%)", "40");
  expect(fill().stops.map((stop) => stop.position)).toEqual([25000, 40000, 100000]);
  expect(field(root, "分岐点の位置(%)").value).toBe("40");
  await setOpacity(root, "分岐点の色", "50");
  expect(fill().stops[1]).toMatchObject({ position: 40000, color: { value: "000000", alpha: 50000 } });
  button(root, "色の順序を反転").click();
  await frame();
  expect(fill().stops.map((stop) => stop.position)).toEqual([0, 60000, 75000]);
  expect(field(root, "分岐点の位置(%)").value).toBe("60");
  // 別の要素へ移ると、選択は先頭に戻る。
  ui.canvas.select(["t0"]);
  await frame();
  ui.canvas.select(["r0"]);
  await frame();
  expect(field(root, "分岐点の位置(%)").value).toBe("0");
});

it("分岐点のつまみの矢印キーで位置を変え、図形は動かさず、Deleteで分岐点だけ消す", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const element = () => ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement;
  await change(root, "塗りの種類", "gradient");
  button(root, "分岐点を追加").click();
  await frame();
  const frameBefore = element().frame;
  pickStop(root, 1);
  const press = async (key: string, shiftKey = false) => {
    root.querySelector(`[aria-label="選択中の分岐点"]`)!.dispatchEvent(new KeyboardEvent("keydown", { key, shiftKey, bubbles: true }));
    await frame();
  };
  await press("ArrowRight");
  await press("ArrowRight", true);
  expect(element().fill).toMatchObject({ stops: [{ position: 0 }, { position: 61000 }, { position: 100000 }] });
  await press("Delete");
  expect(element().fill).toMatchObject({ stops: [{ position: 0 }, { position: 100000 }] });
  expect(element().frame).toEqual(frameBefore);
  expect(ui.canvas.editor.drawingDeck().slides[0]!.elements).toHaveLength(2);
});

it("スライド背景と複数選択の図形でも帯で分岐点を足せる", async () => {
  const root = setup();
  ui.showSlideSettings();
  await frame();
  await change(root, "塗りの種類", "gradient");
  await clickTrack(root, 30);
  expect(ui.canvas.editor.drawingDeck().slides[0]!.background).toMatchObject({
    stops: [{ position: 0 }, { position: 30000 }, { position: 100000 }],
  });
  ui.canvas.select(["r0", "t0"]);
  await frame();
  await change(root, "塗りの種類", "gradient");
  await clickTrack(root, 60);
  for (const element of ui.canvas.editor.drawingDeck().slides[0]!.elements)
    expect((element as ShapeElement).fill).toMatchObject({ stops: [{ position: 0 }, { position: 60000 }, { position: 100000 }] });
});

it("取り込んだ任意の焦点は9点のどれも選ばず、別の書式変更で保つ", async () => {
  const root = setup("office");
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
  // 描画用の値で作った操作は、保存用の文書へ戻してから渡す。
  const operations = ui.canvas.editor.storeDrawingOperations([{ type: "setElementProps", elementId: "r0", props: { fill: gradient } }]);
  expect(ui.canvas.editor.transact({ operations }).ok).toBe(true);
  await frame();
  expect(root.querySelectorAll('.pg-gradient-focus [aria-pressed="true"]')).toHaveLength(0);
  await change(root, "グラデーションの形", "rect");
  await setOpacity(root, "分岐点の色", "50");
  expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill).toMatchObject({ path: { kind: "rect", focus } });
});

it("取り込んだグラデーションの未編集の分岐点を別の書式変更で失わない", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  await change(root, "塗りの種類", "gradient");
  const before = (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill;
  await change(root, "横幅(cm)", "4");
  expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).fill).toEqual(before);
});

it("ページ番号は文書の範囲で全体を、スライドの範囲でこのスライドの表示を設定する", async () => {
  const root = setup();
  // 文書で番号を使っていない間は、スライドの範囲に欄を出さず、文書の設定へ移るボタンだけを置く。
  ui.showSlideSettings();
  expect(field(root, "このスライドに番号を表示")).toBeNull();
  button(root, "ページ番号を設定").click();
  expect(ui.inspectorScope).toBe("document");
  expect(root.querySelector("dialog[open]")).toBeNull();
  await change(root, "ページ番号を表示", true);
  expect(ui.canvas.editor.deck.pageNumbering).toEqual({ enabled: true, start: 1 });
  await change(root, "1枚目の番号", "0");
  expect(ui.canvas.editor.deck.pageNumbering?.start).toBe(0);
  ui.canvas.selectSlide(1);
  ui.showScope("slide");
  expect(root.querySelector('[data-section="slide-page-number"]')!.textContent).toContain("番号: 1");
  await change(root, "このスライドに番号を表示", false);
  expect(pageNumberElement(ui.canvas.editor.drawingDeck().slides[1]!)!.pageNumber?.visible).toBe(false);
  ui.showSlideSettings("page-numbering");
  const section = root.querySelector('[data-section="page-numbering"]')!;
  expect(section.textContent).toContain("1枚目: 0 / 2枚目: なし / 3枚目: 2");
  button(root, "表紙の番号を隠し、2枚目を1にする").click();
  expect(pageNumberElement(ui.canvas.editor.drawingDeck().slides[0]!)!.pageNumber?.visible).toBe(false);
  expect(button(root, "表紙の番号を隠し、2枚目を1にする（設定済み）").disabled).toBe(true);
});

it("番号枠を選ぶと、スタイルにこのスライドの番号の表示を出す", async () => {
  const root = setup();
  ui.showSlideSettings("page-numbering");
  await change(root, "ページ番号を表示", true);
  ui.canvas.select([pageNumberElement(ui.canvas.editor.drawingDeck().slides[0]!)!.id]);
  expect(root.querySelector('.pg-inspector [data-inspector-tab="style"] [data-section="slide-page-number"]')).not.toBeNull();
});

it("スライドの範囲で背景を、文書の範囲で配色を変更でき、範囲の階層で切り替える", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const scopes = () => [...root.querySelectorAll<HTMLButtonElement>(".pg-scope-bar button")].map((b) => b.textContent);
  expect(scopes()).toEqual(["文書", "スライド1", "図形"]);
  root.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="slide"]')!.click();
  expect(ui.inspectorScope).toBe("slide");
  expect(ui.canvas.editor.drawingDeck().slides[0]!.background).toBeDefined();
  expect(field(root, "スライド背景")).not.toBeNull();
  expect(field(root, "アクセント 1")).toBeNull();
  root.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')!.click();
  expect(scopes()).toEqual(["文書", "スライド1"]);
  await change(root, "アクセント 1", "#123456");
  expect(ui.canvas.editor.deck.theme.colors.accent1).toBe("123456");
  // 要素を選ぶと、文書の範囲から要素の範囲に戻る。
  ui.canvas.select(["r0"]);
  expect(ui.inspectorScope).toBe("element");
});

it("文字の取り消し線・上付き・文字間隔・リンクを設定・解除できる", async () => {
  const root = setup();
  ui.canvas.select(["t0"]);
  await change(root, "取り消し線", true);
  await change(root, "上付き・下付き", "30000");
  await change(root, "文字間隔(pt)", "-1.5");
  await change(root, "リンク(URL)", "https://example.com/");
  const style = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style;
  expect(style()).toMatchObject({ strike: true, baseline: 30000, characterSpacing: -150, link: { url: "https://example.com/" } });
  await change(root, "リンク(URL)", "");
  expect(style().link).toBeUndefined();
});

it("回転角度と反転を数値とチェックで指定し、テキストの余白を変更できる", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  await change(root, "回転(度)", "-90");
  await change(root, "左右反転", true);
  const shape = () => (ui.canvas.editor.drawingDeck().slides[0]!.elements[1] as ShapeElement).frame;
  expect(shape()).toMatchObject({ rot: 270 * 60000, flipH: true, flipV: false });
  ui.canvas.select(["t0"]);
  await change(root, "左余白(pt)", "10");
  expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).text!.insets.left).toBe(127000);
});

it("要素の名前と代替テキストを編集できる", async () => {
  const root = setup();
  ui.canvas.select(["r0"]);
  const name = field(root, "名前");
  name.value = "強調枠";
  name.dispatchEvent(new Event("change"));
  const alt = field<HTMLTextAreaElement>(root, "代替テキスト");
  alt.value = "重要な数値を囲む枠";
  alt.dispatchEvent(new Event("change"));
  expect(ui.canvas.editor.drawingDeck().slides[0]!.elements[1]).toMatchObject({ name: "強調枠", description: "重要な数値を囲む枠" });
});

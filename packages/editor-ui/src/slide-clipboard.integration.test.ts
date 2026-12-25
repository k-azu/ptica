// @vitest-environment happy-dom

import {
  addSlide,
  createDeck,
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  type Deck,
  Editor,
  type Fill,
  setPlainText,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { loadDocument } from "../../../tests/fixtures/office-sdk.ts";
import { decodeSlides, encodeSlides, SLIDE_CLIPBOARD, SLIDE_CLIPBOARD_PREFIX } from "../../canvas/src/slide-clipboard.ts";
import { StandardEditor } from "./standard-editor.ts";

const editors: StandardEditor[] = [];
afterEach(() => {
  for (const ui of editors) ui.dispose();
  editors.length = 0;
  document.body.replaceChildren();
});
function setup(
  deck: Deck = { ...createEmptyDeck(), slides: Array.from({ length: 5 }, (_, i) => ({ ...createSlide(`s${i}`), notes: `ノート${i}` })) },
  images = {},
) {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck, images });
  editors.push(ui);
  const thumb = (id: string) => root.querySelector<HTMLButtonElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
  const click = (id: string, metaKey = false) => {
    thumb(id).dispatchEvent(new MouseEvent("click", { bubbles: true, metaKey }));
    thumb(id).focus();
  };
  return { ui, root, thumb, click };
}
function clipboard(target: Element, type: string, data = new DataTransfer()) {
  const event = new ClipboardEvent(type, { bubbles: true, cancelable: true, clipboardData: data });
  target.dispatchEvent(event);
  return { event, data };
}
const selected = (root: Element) => [...root.querySelectorAll<HTMLElement>('.pg-thumb[aria-pressed="true"]')].map((e) => e.dataset.slideId);

it("複数ページを資料順にコピーし、貼り付け先の選択末尾へスナップショットを一括追加する", () => {
  const { ui, root, thumb, click } = setup();
  click("s3");
  click("s1", true);
  const version = ui.canvas.editor.version;
  const { event, data } = clipboard(thumb("s1"), "copy");
  expect(event.defaultPrevented).toBe(true);
  expect(data.getData(SLIDE_CLIPBOARD)).toMatch(/^ptica-slides:/);
  expect(data.getData("text/plain")).not.toContain("ptica-slides:");
  expect(data.getData("text/html")).toContain("data-ptica-clipboard");
  expect(ui.canvas.editor.version).toBe(version);
  ui.canvas.execute([{ type: "setSlideProps", slideId: "s1", props: { notes: "コピー後の変更" } }]);
  click("s4");
  click("s0", true);
  const before = ui.canvas.editor.deck;
  expect(clipboard(thumb("s0"), "paste", data).event.defaultPrevented).toBe(true);
  const pasted = ui.canvas.editor.deck.slides.slice(5);
  expect(pasted.map((s) => s.notes)).toEqual(["ノート1", "ノート3"]);
  expect(selected(root)).toEqual(pasted.map((s) => s.id));
  expect(document.activeElement).toBe(thumb(pasted[0]!.id));
  expect(ui.canvas.state.selection).toEqual([]);
  const after = ui.canvas.editor.deck;
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
  ui.canvas.redo();
  expect(ui.canvas.editor.deck).toEqual(after);
});

it("全ページを切り取った空の一覧にも貼り付けでき、それぞれ1回のUndoで戻せる", () => {
  const { ui, root, thumb, click } = setup();
  const before = ui.canvas.editor.deck;
  click("s0");
  for (let i = 1; i < 5; i++) click(`s${i}`, true);
  const { data } = clipboard(thumb("s4"), "cut");
  expect(ui.canvas.editor.deck.slides).toHaveLength(0);
  expect(document.activeElement).toBe(root.querySelector(".pg-slides"));
  clipboard(root.querySelector(".pg-slides")!, "paste", data);
  expect(ui.canvas.editor.deck.slides.map((s) => s.notes)).toEqual(before.slides.map((s) => s.notes));
  ui.canvas.undo();
  expect(ui.canvas.editor.deck.slides).toHaveLength(0);
  ui.canvas.undo();
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("同じマスターと画像がある資料ではレイアウト参照を保ち、繰り返してもIDが衝突しない", () => {
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "s") });
  const element = editor.deck.slides[0]!.elements[0]!;
  editor.transact({ operations: setPlainText(editor.deck, { elementId: element.id }, "コピー本文") });
  const text = encodeSlides(editor.deck, ["s"], {});
  for (let i = 0; i < 2; i++) {
    const result = decodeSlides(editor.deck, {}, text, 1);
    expect(editor.transact({ operations: result.operations }).ok).toBe(true);
    expect(editor.deck.slides[1]!.masterLayoutId).toBe(editor.deck.slides[0]!.masterLayoutId);
    expect(editor.deck.slides[1]!.elements[0]!.placeholder).toEqual(element.placeholder);
    expect(JSON.stringify(editor.deck.slides[1])).toContain("コピー本文");
  }
  expect(new Set(editor.deck.slides.map((s) => s.id)).size).toBe(3);
});

it("別の編集画面へ画像・ノートをコピーし、使わない画像は含めず、Undo後も画像を上書きしない", () => {
  const deck = createEmptyDeck();
  deck.assets = ["photo", "unused"].map((id) => ({
    id,
    kind: "image",
    mimeType: "image/png",
    uri: `asset:${id}`,
    pixelWidth: 1,
    pixelHeight: 1,
  }));
  deck.slides = [createSlide("image", [createImage("img", "photo", createFrame(0, 0, 100, 100))]), createSlide("unused-slide")];
  deck.slides[0]!.notes = "画像ノート";
  deck.slides[0]!.elements.push(
    createTextBox(
      "bullet",
      createFrame(0, 100, 100, 100),
      createTextBody([createParagraph([], { bullet: { kind: "image", assetId: "photo", size: 100000 } })]),
    ),
  );
  const a = setup(deck, { photo: new Uint8Array([1]) });
  const b = setup();
  a.click("image");
  const { data } = clipboard(a.thumb("image"), "copy");
  b.click("s0");
  clipboard(b.thumb("s0"), "paste", data);
  expect(a.ui.canvas.editor.deck.slides).toHaveLength(2);
  expect(b.ui.canvas.editor.deck.slides[1]!.notes).toBe("画像ノート");
  const firstAsset = b.ui.canvas.editor.deck.assets[0]!.id;
  expect(loadDocument(b.ui.save()).images[firstAsset]).toEqual(new Uint8Array([1]));
  b.ui.canvas.undo();
  clipboard(b.thumb("s0"), "paste", data);
  const secondAsset = b.ui.canvas.editor.deck.assets[0]!.id;
  expect(firstAsset).not.toBe(secondAsset);
  expect(b.ui.canvas.editor.deck.assets).toHaveLength(1);
  expect(loadDocument(b.ui.save()).images[secondAsset]).toEqual(new Uint8Array([1]));
});

it("pastes slides on the canvas too, but not while editing is locked, and changes nothing for broken data or another slide size", () => {
  const { ui, root, thumb, click } = setup();
  click("s0");
  const { data } = clipboard(thumb("s0"), "copy");
  const count = ui.canvas.editor.deck.slides.length;
  ui.canvas.focus();
  clipboard(root.querySelector(".pg-canvas")!, "paste", data);
  expect(ui.canvas.editor.deck.slides).toHaveLength(count + 1);
  expect(ui.canvas.editor.deck.slides[1]!.notes).toBe("ノート0");
  ui.canvas.undo();
  const before = ui.canvas.editor.deck;
  ui.canvas.lockEditing(true);
  clipboard(thumb("s0"), "paste", data);
  expect(ui.canvas.editor.deck).toBe(before);
  ui.canvas.lockEditing(false);
  data.setData(SLIDE_CLIPBOARD, `${SLIDE_CLIPBOARD_PREFIX}invalid`);
  clipboard(thumb("s0"), "paste", data);
  expect(ui.canvas.editor.deck).toBe(before);
  const other = { ...before, slideSize: { ...before.slideSize, cx: before.slideSize.cx + 1 } };
  data.setData(SLIDE_CLIPBOARD, encodeSlides(other, ["s0"], {}));
  clipboard(thumb("s0"), "paste", data);
  expect(ui.canvas.editor.deck).toBe(before);
  expect(ui.notice?.text).toContain("寸法");
});

it("VSCodeが以前のキャンバスへ送ったイベントも、フォーカス中の別の一覧だけで扱う", () => {
  const a = setup(),
    b = setup();
  a.click("s0");
  b.click("s2");
  const aBefore = a.ui.canvas.editor.deck;
  const { data } = clipboard(a.root.querySelector(".pg-canvas")!, "copy");
  b.click("s4");
  clipboard(a.root.querySelector(".pg-canvas")!, "paste", data);
  expect(b.ui.canvas.editor.deck.slides[5]!.notes).toBe("ノート2");
  expect(a.ui.canvas.editor.deck).toBe(aBefore);
});

it("copies and pastes slides by the menu, and tells when the clipboard holds something else", async () => {
  const { ui, root, thumb, click } = setup();
  const item = (label: string) =>
    [...root.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((b) => b.firstChild!.textContent === label)!;
  click("s1");
  thumb("s1").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  item("コピー").click();
  click("s3");
  thumb("s3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  item("貼り付け").click();
  await vi.waitFor(() => expect(ui.canvas.editor.deck.slides[4]?.notes).toBe("ノート1"));
  expect(document.activeElement).toBe(thumb(ui.canvas.editor.deck.slides[4]!.id));
  expect(ui.notice).toBeUndefined();

  const before = ui.canvas.editor.deck;
  const text = new DataTransfer();
  text.setData("text/plain", "文字");
  clipboard(thumb("s3"), "paste", text);
  expect(ui.canvas.editor.deck).toBe(before);
  expect(ui.notice?.text).toBe("「貼り付け」ができませんでした。スライドをコピーしてから、もう一度試してください。");
});

const themedBackgrounds: Fill[] = [
  { kind: "solid", color: { kind: "theme", value: "accent1", alpha: 65000 } },
  {
    kind: "pattern",
    preset: "pct50",
    foreground: { kind: "theme", value: "accent1", alpha: 65000 },
    background: { kind: "theme", value: "accent2", transforms: [{ kind: "lumMod", value: 50000 }] },
  },
  {
    kind: "gradient",
    angle: 0,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1", alpha: 65000 } },
      { position: 100000, color: { kind: "theme", value: "accent2", transforms: [{ kind: "lumMod", value: 50000 }] } },
    ],
  },
];
it.each(themedBackgrounds)("別テーマへの貼り付けで背景の色と透明度を保持し、Undo/Redoできる: $kind", (background) => {
  const source = createEmptyDeck();
  source.theme.colors.accent1 = "FF0000";
  source.theme.colors.accent2 = "00FF00";
  source.slides = [{ ...createSlide("source"), background }];
  const before = structuredClone(source);
  const destination = createEmptyDeck();
  destination.theme.colors.accent1 = "0000FF";
  destination.theme.colors.accent2 = "FFFFFF";
  const editor = new Editor(destination);
  const result = decodeSlides(destination, {}, encodeSlides(source, ["source"], {}), 0);
  expect(editor.transact({ operations: result.operations }).ok).toBe(true);
  const red = { kind: "rgb", value: "FF0000", alpha: 65000 };
  const green = { kind: "rgb", value: "00FF00", transforms: [{ kind: "lumMod", value: 50000 }] };
  const expected =
    background.kind === "solid"
      ? { ...background, color: red }
      : background.kind === "pattern"
        ? { ...background, foreground: red, background: green }
        : {
            ...background,
            stops: [
              { position: 0, color: red },
              { position: 100000, color: green },
            ],
          };
  expect(editor.deck.slides[0]!.background).toEqual(expected);
  const pasted = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(destination);
  editor.redo();
  expect(editor.deck).toEqual(pasted);
  expect(source).toEqual(before);
  const sameTheme = new Editor(source);
  expect(sameTheme.transact({ operations: decodeSlides(source, {}, encodeSlides(source, ["source"], {}), 1).operations }).ok).toBe(true);
  expect(sameTheme.deck.slides[1]!.background).toEqual(background);
});

import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { base64 } from "./base64.ts";
import { layoutDeck, textMeasurement, viewDeck } from "./view-data.ts";

it("Webviewで新規配置と再配置の文字を測るときは対象マスターのフォントを使う", () => {
  const deck = createEmptyDeck();
  const theme = structuredClone(deck.theme);
  theme.fonts.minor.latin = "Courier New";
  const slide = { ...createSlide("s"), masterLayoutId: "l" };
  deck.slides.push(slide);
  deck.masters = [{ id: "m", name: "原本", theme, background: slide.background, elements: [] }];
  deck.masterLayouts = [{ id: "l", name: "表紙", masterId: "m", background: slide.background, elements: [] }];
  const insertion = layoutDeck(deck, {
    type: "addContent",
    slideId: "s",
    content: { type: "text", id: "t", text: "タイトル", width: 100 },
  });
  expect(insertion.slides).toEqual([]);
  expect(insertion.theme.fonts.minor.latin).toBe("Courier New");
  const reflow = layoutDeck(deck, { type: "reflowSlide", slideId: "s" });
  expect(reflow.theme).toEqual(theme);
  expect(reflow.slides).toEqual([slide]);
  expect(deck.theme).not.toEqual(theme);
});

it("描画するページと参照画像に限定し、元の文書を変えない", () => {
  const deck = createEmptyDeck();
  deck.assets.push(
    { id: "used", uri: "asset:used", mimeType: "image/png", kind: "image", pixelWidth: 1, pixelHeight: 1 },
    { id: "other", uri: "asset:other", mimeType: "image/png", kind: "image", pixelWidth: 1, pixelHeight: 1 },
  );
  deck.slides.push(
    createSlide("a", [createGroup("group", [createImage("image", "used", createFrame(0, 0, 1000, 1000))])]),
    createSlide("b"),
  );
  const original = structuredClone(deck);
  const selected = viewDeck(deck, [deck.slides[0]!]);
  expect(selected.slides.map((s) => s.id)).toEqual(["a"]);
  expect(selected.assets.map((a) => a.id)).toEqual(["used"]);
  expect(deck).toEqual(original);
});

it("表のない提案は計測せず、表のある変更ページだけを計測する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a"), createSlide("b", [createGroup("group", [createTable("t", createFrame(0, 0, 1000000, 1000000))])]));
  const editor = new Editor(deck);
  expect(textMeasurement(editor.propose({ baseVersion: 0, operations: [{ type: "moveSlide", slideId: "a", index: 1 }] }))).toBeUndefined();
  expect(
    textMeasurement(editor.propose({ baseVersion: 0, operations: [{ type: "setSlideProps", slideId: "a", props: { notes: "変更" } }] })),
  ).toBeUndefined();
  const measured = textMeasurement(
    editor.propose({ baseVersion: 0, operations: [{ type: "setElementProps", elementId: "t", props: { name: "表" } }] }),
  );
  expect(measured?.preview?.slides.map((s) => s.id)).toEqual(["b"]);
});

it("追加・削除の提案は既存の表を再計測せず、追加ページの表だけを対象にする", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("old", [createTable("old-table", createFrame(0, 0, 1000000, 1000000))]));
  const editor = new Editor(deck);
  const blank = createSlide("blank");
  expect(
    textMeasurement(editor.propose({ baseVersion: 0, operations: [{ type: "insertSlide", index: 1, slide: blank }] })),
  ).toBeUndefined();
  expect(textMeasurement(editor.propose({ baseVersion: 0, operations: [{ type: "deleteSlide", slideId: "old" }] }))).toBeUndefined();
  const table = createSlide("new", [createGroup("g", [createTable("new-table", createFrame(0, 0, 1000000, 1000000))])]);
  const proposal = editor.propose({ baseVersion: 0, operations: [{ type: "insertSlide", index: 1, slide: table }] });
  expect(textMeasurement(proposal)?.preview?.slides.map((s) => s.id)).toEqual(["new"]);
});

it("大きな画像と空のデータをBase64で欠損なく変換する", () => {
  const data = Uint8Array.from({ length: 2 * 1024 * 1024 + 3 }, (_, i) => i % 256);
  expect(base64(data)).toBe(Buffer.from(data).toString("base64"));
  expect(base64(new Uint8Array())).toBe("");
});

it("自動調整する文字の変更と親グループの変更だけを計測対象に含める", () => {
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 1000000, 1000000);
  const text = createTextBox("text", frame, createTextBody([], { autofit: { kind: "resizeShape" } }));
  deck.slides.push(createSlide("a", [createGroup("group", [text])]), createSlide("b", [createTextBox("fixed", frame, createTextBody([]))]));
  const editor = new Editor(deck);
  for (const id of ["text", "group", "fixed"]) {
    const measured = textMeasurement(
      editor.propose({ baseVersion: 0, operations: [{ type: "setElementProps", elementId: id, props: { name: "変更" } }] }),
    );
    expect(measured?.preview?.slides.map((s) => s.id)).toEqual(id === "fixed" ? undefined : ["a"]);
  }
});

it("自動配置は変更されたページだけを再計測する", () => {
  const deck = createEmptyDeck();
  for (let i = 0; i < 40; i++) {
    const id = `s${i}`,
      elementId = `text${i}`;
    deck.slides.push({
      ...createSlide(id, [
        createTextBox(elementId, createFrame(0, 0, 1000000, 100000), createTextBody([createParagraph([createTextRun("本文")])])),
      ]),
      layout: { type: "element", elementId },
    });
  }
  const editor = new Editor(deck);
  const proposal = editor.propose({
    baseVersion: 0,
    operations: [{ type: "setElementProps", elementId: "text20", props: { name: "変更" } }],
  });
  expect(textMeasurement(proposal)?.preview?.slides.map((s) => s.id)).toEqual(["s20"]);
});

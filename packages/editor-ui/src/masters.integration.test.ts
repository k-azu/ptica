// @vitest-environment happy-dom
import {
  addSlide,
  addStandardMaster,
  applyMasterLayout,
  createDeck,
  createEmptyDeck,
  createFrame,
  createImage,
  createMasterLayout,
  createShape,
  createSlide,
  type Deck,
  deleteMasterLayout,
  deleteSlideMaster,
  Editor,
  masterPlaceholder,
  type Operation,
  setDefaultMasterLayout,
  setPlainText,
  slideTheme,
  upsertSlideMaster,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

// Every test builds the standard editor with master and layout previews in happy-dom, where style updates take
// most of the time. Tests take up to three seconds in a full run, so give them room under concurrent load.
vi.setConfig({ testTimeout: 20_000 });

let ui: StandardEditor;
afterEach(() => {
  for (const d of document.querySelectorAll("dialog")) d.close();
  ui?.dispose();
  document.body.replaceChildren();
});
function setup(files?: StandardEditorOptions["files"]) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const e = new Editor(deck);
  e.transact({
    operations: upsertSlideMaster(e.deck, {
      id: "m",
      name: "標準",
      background: deck.slides[0]!.background,
      elements: [createShape("logo", "rect", createFrame(0, 0, 100000, 100000)), masterPlaceholder("title", "title")],
    }),
  });
  e.transact({ operations: createMasterLayout(e.deck, "m", "l", "タイトル") });
  e.transact({ operations: applyMasterLayout(e.deck, "s", "l") });
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: e.deck, ...(files ? { files } : {}) });
  return root;
}
const button = (root: ParentNode, text: string) =>
  [...root.querySelectorAll("button")].find((b) => b.textContent === text || b.getAttribute("aria-label") === text)!;

function setupImport() {
  const source = createDeck();
  source.masters![0]!.name = "外部デザイン";
  const root = setup({
    owner: "application",
    loadDocumentSource: async () => ({ deck: source, images: {} }),
  });
  const before = ui.canvas.editor.deck;
  const importOnce = async () => {
    button(root, "マスターを編集").click();
    const dialog = root.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
    button(dialog, "別のファイルから取り込む").click();
    button(dialog, "Pticaファイルを選ぶ").click();
    await vi.waitFor(() => expect(dialog.querySelector('[aria-label="取り込む: 外部デザイン"]')).not.toBeNull());
    expect(root.querySelectorAll("dialog[open]")).toHaveLength(1);
    expect(button(dialog, "選択したマスターを取り込む").disabled).toBe(true);
    dialog.querySelector<HTMLInputElement>('[aria-label="取り込む: 外部デザイン"]')!.click();
    button(dialog, "選択したマスターを取り込む").click();
    await vi.waitFor(() => expect(dialog.querySelector(".pg-master-import")).toBeNull());
    expect(ui.canvas.editor.deck).toEqual(before);
    expect(button(dialog, "マスター: 外部デザイン")).toBeDefined();
    return dialog;
  };
  return { before, importOnce };
}

it("別文書の原本を同じ編集画面で選び、破棄しても通常文書を変えない", async () => {
  const { before, importOnce } = setupImport();
  button(await importOnce(), "変更を破棄して終了").click();
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("別文書の原本の保存を1回のUndo/Redoで戻せる", async () => {
  const { before, importOnce } = setupImport();
  button(await importOnce(), "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.masters).toHaveLength(2);
  expect(ui.canvas.editor.deck.masterLayouts).toHaveLength(7);
  expect(ui.canvas.editor.deck.slides).toEqual(before.slides);
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBe(before.defaultMasterLayoutId);
  const after = ui.canvas.editor.deck;
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
  expect(ui.canvas.editor.redo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(after);
});

it("Undo後の原本取り込みは履歴に残るIDを再利用しない", async () => {
  const { before, importOnce } = setupImport();
  button(await importOnce(), "変更を保存して終了").click();
  const after = ui.canvas.editor.deck;
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
  button(await importOnce(), "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.masters![1]!.id).not.toBe(after.masters![1]!.id);
});

it("画像が欠落した原本は一部だけ取り込まず、原本編集にも追加しない", async () => {
  const source = createDeck();
  source.assets = [{ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
  source.masters![0]!.elements.push(createImage("logo", "image", createFrame(0, 0, 100, 100)));
  const root = setup({ owner: "application" as const, loadDocumentSource: async () => ({ deck: source, images: {} }) });
  const before = ui.canvas.editor.deck;
  button(root, "マスターを編集").click();
  button(root, "別のファイルから取り込む").click();
  button(root, "Pticaファイルを選ぶ").click();
  await vi.waitFor(() => expect(root.querySelector('[aria-label="取り込む: 標準マスター"]')).not.toBeNull());
  root.querySelector<HTMLInputElement>('[aria-label="取り込む: 標準マスター"]')!.click();
  button(root, "選択したマスターを取り込む").click();
  await vi.waitFor(() => expect(ui.notice?.text).toContain("この文書のマスターは取り込めませんでした"));
  button(root, "マスター編集に戻る").click();
  button(root, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("寸法違い・マスターなし・読み込み中のキャンセルでは原本を追加しない", async () => {
  const data = { deck: createDeck(), images: {} };
  data.deck.slideSize.cx++;
  const load = vi.fn(async () => data);
  const root = setup({ owner: "application" as const, loadDocumentSource: load });
  const before = ui.canvas.editor.deck;
  button(root, "マスターを編集").click();
  button(root, "別のファイルから取り込む").click();
  button(root, "Pticaファイルを選ぶ").click();
  await vi.waitFor(() => expect(ui.notice?.text).toContain("スライドの寸法が違います"));
  expect(button(root, "選択したマスターを取り込む").disabled).toBe(true);
  load.mockResolvedValueOnce({ deck: createEmptyDeck(), images: {} });
  button(root, "Pticaファイルを選ぶ").click();
  await vi.waitFor(() => expect(ui.notice?.text).toContain("マスターのある文書を選んでください"));
  let resolve!: (value: typeof data) => void;
  load.mockImplementationOnce(
    () =>
      new Promise((done) => {
        resolve = done;
      }),
  );
  button(root, "Pticaファイルを選ぶ").click();
  button(root, "マスター編集に戻る").click();
  resolve({ deck: createDeck(), images: {} });
  await Promise.resolve();
  expect(root.querySelector(".pg-master-import")).toBeNull();
  button(root, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck).toEqual(before);
});
function originalAction(root: ParentNode, label: string) {
  const item = root.querySelector<HTMLButtonElement>('.pg-master-item[aria-pressed="true"]')!;
  item.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  button(root, label === "選択した原本を削除" ? "レイアウトを削除" : label).click();
}

it("未選択のサムネイルを右クリックして操作し、マスターと配下のレイアウトを一括削除できる", () => {
  const root = setup();
  ui.canvas.editor.transact({ operations: setDefaultMasterLayout(ui.canvas.editor.deck, "l") });
  ui.canvas.editor.transact({ operations: addStandardMaster(ui.canvas.editor.deck, "spare", "予備") });
  const before = ui.canvas.editor.deck,
    dialog = open(root);
  button(dialog, "マスター: 予備").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(button(dialog, "マスター: 予備").getAttribute("aria-pressed")).toBe("true");
  expect(dialog.querySelector('[role="menu"]')?.getAttribute("aria-label")).toBe("マスターの操作");
  button(dialog, "レイアウトを追加").click();
  const added = button(dialog, "レイアウト: 新しいレイアウト");
  added.dispatchEvent(new KeyboardEvent("keydown", { key: "F10", shiftKey: true, bubbles: true, cancelable: true }));
  expect(dialog.querySelector('[role="menu"]')?.getAttribute("aria-label")).toBe("レイアウトの操作");
  dialog.querySelector('[role="menu"]')!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  expect(document.activeElement).toBe(added);
  button(dialog, "レイアウトの操作").click();
  button(dialog, "レイアウトを削除").click();
  expect(dialog.querySelector('[aria-label="レイアウト: 新しいレイアウト"]')).toBeNull();
  button(dialog, "マスターの操作").click();
  button(dialog, "マスターを削除（配下のレイアウトを含む）").click();
  expect(dialog.querySelector('[aria-label="マスター: 予備"]')).toBeNull();
  expect(dialog.querySelectorAll(".pg-master-layout")).toHaveLength(1);
  expect(ui.canvas.editor.deck).toEqual(before);
  button(dialog, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.masters).toHaveLength(1);
  expect(ui.canvas.editor.deck.masterLayouts).toHaveLength(1);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("使用中・既定の原本は削除メニューを無効にし、理由を表示する", () => {
  const root = setup();
  ui.canvas.editor.transact({ operations: setDefaultMasterLayout(ui.canvas.editor.deck, "l") });
  const dialog = open(root);
  button(dialog, "マスターの操作").click();
  expect(button(dialog, "マスターを削除（配下のレイアウトを含む）").disabled).toBe(true);
  expect(dialog.querySelector(':scope > [role="status"]')!.textContent).toContain(
    "このマスターは削除できません。追加時の既定のレイアウトです。",
  );
  button(dialog, "レイアウト: タイトル").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(button(dialog, "追加時の既定に設定").disabled).toBe(true);
  expect(button(dialog, "レイアウトを削除").disabled).toBe(true);
});
function openLayouts(root: HTMLElement) {
  const thumb = root.querySelector('.pg-thumb[aria-pressed="true"]') ?? root.querySelector(".pg-thumb");
  thumb!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  button(root, "レイアウトを変更").click();
}
it("共通図形は通常編集で選択せず、空枠の案内は本文に書かない", () => {
  const root = setup(),
    logo = root.querySelector<HTMLElement>('.pg-canvas [data-element-id="logo"]')!;
  expect(logo.dataset.masterGraphic).toBe("true");
  logo.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  expect(ui.canvas.state.selection).toEqual([]);
  const slot = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(root.querySelector(".pg-canvas .cx-placeholder-prompt")?.textContent?.replace(/\u200b/g, "")).toBe("タイトルを入力");
  ui.canvas.editor.transact({ operations: setPlainText(ui.canvas.editor.deck, { elementId: slot.id }, "本文") });
  expect(root.querySelector(".pg-canvas .cx-placeholder-prompt")).toBeNull();
  expect(root.querySelector('.pg-canvas [data-element-id="logo"]')).toBe(logo);
});
it("セクションの折りたたみは文書を変更せず、解除してもスライドを残す", () => {
  const root = setup();
  ui.canvas.editor.transact({
    operations: [{ type: "setDeckProps", props: { sections: [{ id: "sec", name: "本編", slideIds: ["s"] }] } }],
  });
  const before = ui.canvas.editor.deck,
    header = root.querySelector<HTMLButtonElement>(".pg-section-toggle")!;
  header.click();
  expect(root.querySelector<HTMLButtonElement>(".pg-thumb")!.hidden).toBe(true);
  expect(ui.canvas.editor.deck).toBe(before);
  header.click();
  expect(root.querySelector<HTMLButtonElement>(".pg-thumb")!.hidden).toBe(false);
  root.querySelector(".pg-section-header")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
  button(root, "セクションを解除（スライドは残す）").click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(1);
  expect(ui.canvas.editor.deck.sections).toBeUndefined();
});

it("原本の画像や別ページを含む文書から、入力枠だけを独立してコピーできる", async () => {
  const { encodeElements, decodeElements } = await import("../../canvas/src/element-clipboard.ts");
  setup();
  ui.canvas.editor.transact({
    operations: [
      { type: "insertSlide", index: 1, slide: createSlide("second") },
      { type: "setDeckProps", props: { sections: [{ id: "sec", name: "本編", slideIds: ["s", "second"] }] } },
    ],
  });
  const id = ui.canvas.editor.deck.slides[0]!.elements[0]!.id;
  const text = encodeElements(ui.canvas.editor.deck, [id], {}),
    copy = decodeElements(ui.canvas.editor.deck, "second", text);
  expect(ui.canvas.editor.transact({ operations: copy.operations }).ok).toBe(true);
  expect(ui.canvas.editor.deck.slides[1]!.elements[0]!.placeholder).toBeUndefined();
  expect(ui.canvas.editor.deck.sections![0]!.slideIds).toEqual(["s", "second"]);
});

function open(root: HTMLElement) {
  button(root, "マスターを編集").click();
  return root.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
}
function choose(dialog: HTMLElement, label: string) {
  dialog.querySelector<HTMLButtonElement>(`[aria-label="${label}"]`)!.click();
}
/** 原本編集の配色は「テーマ」の範囲にある。 */
function themeScope(dialog: HTMLElement) {
  dialog.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')?.click();
}
function color(dialog: HTMLElement, value: string) {
  themeScope(dialog);
  const field = dialog.querySelector<HTMLInputElement>('[aria-label="アクセント 1"]')!;
  field.value = value;
  field.dispatchEvent(new Event("change", { bubbles: true }));
}
it("1つの編集画面でマスターとレイアウトを切り替え、まとめて保存・Undoできる", () => {
  const root = setup(),
    before = ui.canvas.editor.deck,
    dialog = open(root);
  expect(root.querySelectorAll("dialog[open]")).toHaveLength(1);
  const kind = dialog.querySelector<HTMLSelectElement>('[aria-label="追加する入力枠の種類"]')!;
  choose(dialog, "レイアウト: タイトル");
  kind.value = "body";
  button(dialog, "入力枠を追加").click();
  expect(dialog.querySelectorAll(".pg-canvas [data-element-id]")).toHaveLength(3);
  kind.value = "picture";
  button(dialog, "入力枠を追加").click();
  choose(dialog, "マスター: 標準");
  choose(dialog, "レイアウト: タイトル");
  expect(dialog.querySelectorAll(".pg-canvas [data-element-id]")).toHaveLength(4);
  expect(ui.canvas.editor.deck).toBe(before);
  button(dialog, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.masters![0]!.elements).toHaveLength(3);
  expect(ui.canvas.editor.deck.masterLayouts![0]!.elements).toHaveLength(3);
  expect(ui.canvas.editor.deck.slides[0]!.elements).toHaveLength(3);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
  expect(ui.canvas.editor.redo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck.slides[0]!.elements).toHaveLength(3);
});
it("選択の変更では原本のサムネイルを描き直さず、内容が変わった原本とテーマの影響を受ける原本だけを更新する", () => {
  const root = setup();
  ui.canvas.editor.transact({
    operations: upsertSlideMaster(ui.canvas.editor.deck, {
      id: "other",
      name: "別マスター",
      theme: ui.canvas.editor.deck.theme,
      background: createSlide("blank").background,
      elements: [],
    }),
  });
  const dialog = open(root);
  const thumbnails = () =>
    Object.fromEntries(
      [...dialog.querySelectorAll<HTMLElement>("[data-source-id]")].map((item) => [item.dataset.sourceId, item.querySelector(".cx-slide")]),
    );
  const first = thumbnails();
  expect(Object.values(first).every(Boolean)).toBe(true);
  choose(dialog, "レイアウト: タイトル");
  expect(Object.entries(thumbnails()).every(([id, node]) => node === first[id])).toBe(true);
  choose(dialog, "マスター: 標準");
  color(dialog, "#123456");
  choose(dialog, "マスター: 別マスター");
  const changed = thumbnails();
  expect(changed.m).not.toBe(first.m);
  expect(changed.l).not.toBe(first.l);
  expect(changed.other).toBe(first.other);
});
it("原本の切替・追加・名前変更・テーマ変更を破棄しても通常文書を変えない", () => {
  const root = setup(),
    before = ui.canvas.editor.deck,
    dialog = open(root);
  color(dialog, "#123456");
  originalAction(dialog, "レイアウトを追加");
  originalAction(dialog, "名前を変更");
  const name = dialog.querySelector<HTMLInputElement>("form input")!;
  name.value = "本文用";
  button(dialog, "名前を保存").click();
  expect(dialog.querySelector('[aria-label="レイアウト: 本文用"]')).not.toBeNull();
  button(dialog, "変更を破棄して終了").click();
  expect(ui.canvas.editor.deck).toBe(before);
});
it("テーマとフォントの変更は所属マスターだけに保存し、親文書のショートカットを遮断する", async () => {
  const root = setup();
  ui.canvas.editor.transact({
    operations: upsertSlideMaster(ui.canvas.editor.deck, {
      id: "other",
      name: "別マスター",
      background: createSlide("blank").background,
      elements: [],
    }),
  });
  const before = ui.canvas.editor.deck,
    dialog = open(root);
  button(dialog, "入力枠を追加").dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
  expect(ui.canvas.editor.deck).toBe(before);
  color(dialog, "#123456");
  themeScope(dialog);
  const font = dialog.querySelector<HTMLSelectElement>('[aria-label="本文 日本語フォント"]')!;
  await vi.waitFor(() => expect(font.getAttribute("aria-busy")).toBe("false"));
  const value = [...font.options].find((o) => o.value && o.value !== before.theme.fonts.minor.eastAsian)!.value;
  font.value = value;
  font.dispatchEvent(new Event("change", { bubbles: true }));
  choose(dialog, "レイアウト: タイトル");
  themeScope(dialog);
  expect(dialog.querySelector<HTMLInputElement>('[aria-label="アクセント 1"]')!.value).toBe("#123456");
  choose(dialog, "マスター: 別マスター");
  themeScope(dialog);
  expect(dialog.querySelector<HTMLInputElement>('[aria-label="アクセント 1"]')!.value.toUpperCase()).toBe(
    `#${before.theme.colors.accent1}`,
  );
  button(dialog, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.theme).toEqual(before.theme);
  expect(ui.canvas.editor.deck.masters![1]).toEqual(before.masters![1]);
  const theme = slideTheme(ui.canvas.editor.deck, ui.canvas.editor.deck.slides[0]!);
  expect(theme.colors.accent1).toBe("123456");
  expect(theme.fonts.minor.eastAsian).toBe(value);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
});
it("空の文書でもマスターとレイアウトを作成でき、適用は別の導線で行う", () => {
  const root = document.createElement("div");
  document.body.append(root);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  ui = new StandardEditor(root, { deck });
  const dialog = open(root);
  button(dialog, "マスターを追加").click();
  originalAction(dialog, "レイアウトを追加");
  button(dialog, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.slides[0]!.masterLayoutId).toBeUndefined();
  openLayouts(root);
  const picker = root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトを変更"]')!;
  choose(picker, "適用: 新しいマスター / 新しいレイアウト");
  expect(ui.canvas.editor.deck.slides[0]!.masterLayoutId).toBe(ui.canvas.editor.deck.masterLayouts![0]!.id);
});
it("名前変更は必要時だけ表示し、Escapeで複数原本の編集を失わない", () => {
  const root = setup(),
    dialog = open(root);
  const form = dialog.querySelector<HTMLFormElement>("form")!;
  expect(form.hidden).toBe(true);
  originalAction(dialog, "名前を変更");
  expect(form.hidden).toBe(false);
  button(dialog, "名前変更をキャンセル").click();
  expect(form.hidden).toBe(true);
  dialog.dispatchEvent(new Event("cancel", { cancelable: true }));
  expect(dialog.open).toBe(true);
});
it("refuses to delete a layout in use, and saves the masters on what others changed while the dialog was open", () => {
  const root = setup(),
    dialog = open(root);
  choose(dialog, "レイアウト: タイトル");
  originalAction(dialog, "選択した原本を削除");
  expect(dialog.querySelector(':scope > [role="status"]')!.textContent).toContain(
    "このレイアウトは削除できません。使っているスライドがあります。",
  );
  color(dialog, "#123456");
  const { masters, masterLayouts } = ui.canvas.editor.deck;
  const rename = <T extends { id: string }>(items: T[] = []) => items.map((item) => ({ ...item, name: "By others" }));
  const added = { ...masterLayouts![0]!, id: "added", name: "Added", elements: [] };
  ui.canvas.editor.transact({
    operations: [
      { type: "setSlideProps", slideId: "s", props: { notes: "By others" } },
      { type: "setDeckProps", props: { masters: rename(masters), masterLayouts: [...rename(masterLayouts), added] } },
    ],
  });
  button(dialog, "変更を保存して終了").click();
  expect(dialog.open).toBe(false);
  const { deck } = ui.canvas.editor;
  expect(deck.slides[0]!.notes).toBe("By others");
  // The person changed this master, so their version stays. What only others changed is as they left it.
  expect(deck.masters!.find((item) => item.id === "m")).toMatchObject({ name: "標準", theme: { colors: { accent1: "123456" } } });
  expect(deck.masterLayouts!.find((item) => item.id === "l")).toMatchObject({ name: "By others" });
  expect(deck.masterLayouts!.find((item) => item.id === "added")).toMatchObject({ name: "Added" });
});

it("複数スライドへのレイアウト適用をまとめてUndoする", () => {
  const root = setup();
  ui.canvas.editor.transact({ operations: [{ type: "insertSlide", index: 1, slide: createSlide("s2") }] });
  const before = ui.canvas.editor.deck;
  const thumbs = root.querySelectorAll<HTMLButtonElement>(".pg-thumb");
  thumbs[0]!.click();
  thumbs[1]!.dispatchEvent(new MouseEvent("click", { bubbles: true, ctrlKey: true }));
  openLayouts(root);
  const picker = root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトを変更"]')!;
  expect(picker.textContent).toContain("選択した2枚");
  choose(picker, "適用: 標準 / タイトル");
  expect(ui.canvas.editor.deck.slides.map((s) => s.masterLayoutId)).toEqual(["l", "l"]);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck).toEqual(before);
});

it("新規文書には原本一覧があり、既定はマスター編集、適用は右クリックから行う", () => {
  const root = document.createElement("div");
  document.body.append(root);
  const e = new Editor(createDeck());
  e.transact({ operations: addSlide(e.deck, "first") });
  ui = new StandardEditor(root, { deck: e.deck });
  const original = ui.canvas.editor.deck.slides;
  button(root, "レイアウトから追加").click();
  let picker = root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトから追加"]')!;
  expect(picker.querySelectorAll(".pg-template-gallery button")).toHaveLength(6);
  expect(picker.querySelector("select")).toBeNull();
  expect(picker.textContent).not.toContain("標準マスターを追加");
  button(picker, "閉じる").click();
  const edit = open(root);
  choose(edit, "レイアウト: 左右比較");
  originalAction(edit, "追加時の既定に設定");
  button(edit, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.slides).toEqual(original);
  const id = ui.canvas.editor.deck.defaultMasterLayoutId;
  button(root, "スライドを追加").click();
  expect(ui.canvas.editor.deck.slides[1]!.masterLayoutId).toBe(id);
  button(root, "レイアウトから追加").click();
  picker = root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトから追加"]')!;
  choose(picker, "追加: 標準マスター / 白紙");
  expect(ui.canvas.editor.deck.slides[2]!.elements).toEqual([]);
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBe(id);
  openLayouts(root);
  picker = root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトを変更"]')!;
  expect(picker.textContent).not.toContain("参照を解除");
  choose(picker, "適用: 標準マスター / 左右比較");
  expect(ui.canvas.editor.deck.slides[2]!.masterLayoutId).toBe(id);
  expect(root.querySelector('.pg-header [aria-label="レイアウト"]')).toBeNull();
  expect(root.textContent).not.toContain("構成から追加");
});

it("opens the masters and adds the first slide in a document without slides", () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: createDeck() });
  expect(ui.canvas.editor.deck.slides).toEqual([]);
  const edit = open(root);
  expect(edit.open).toBe(true);
  button(edit, "変更を保存して終了").click();
  button(root, "レイアウトから追加").click();
  const picker = root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトから追加"]')!;
  choose(picker, "追加: 標準マスター / 白紙");
  expect(ui.canvas.editor.deck.slides).toHaveLength(1);
  expect(ui.canvas.state.slideId).toBe(ui.canvas.editor.deck.slides[0]!.id);
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck.slides).toEqual([]);
  button(root, "スライドを追加").click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(1);
});

it("マスター編集の既定設定は保存・破棄・Undoを原本の変更と共有する", () => {
  const root = setup();
  let dialog = open(root);
  choose(dialog, "レイアウト: タイトル");
  originalAction(dialog, "追加時の既定に設定");
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBeUndefined();
  button(dialog, "変更を破棄して終了").click();
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBeUndefined();
  dialog = open(root);
  choose(dialog, "レイアウト: タイトル");
  originalAction(dialog, "追加時の既定に設定");
  button(dialog, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBe("l");
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBeUndefined();
  expect(ui.canvas.editor.redo()?.ok).toBe(true);
  expect(ui.canvas.editor.deck.defaultMasterLayoutId).toBe("l");
});

it("親マスターの階層指定で選んだ階層だけを書式変更し、見本を本文に保存しない", () => {
  const deck = createDeck();
  const master = deck.masters![0]!;
  const body = master.elements.find((el) => el.placeholder?.kind === "body")!;
  const source = createEmptyDeck();
  source.slides.push(createSlide("s", [body]));
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: source, designMode: true });
  ui.canvas.select([body.id]);
  const level = root.querySelector<HTMLSelectElement>('[aria-label="書式を編集する階層"]')!;
  expect(level.options).toHaveLength(9);
  level.value = "2";
  level.dispatchEvent(new Event("change", { bubbles: true }));
  ui.canvas.text.format({ size: 2500 });
  const changed = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  if (changed.type !== "shape") throw new Error("本文枠がありません");
  expect(changed.text!.paragraphs.map((p) => p.endStyle.size)).toEqual([1800, 1800, 2500, 1800, 1800, 1800, 1800, 1800, 1800]);
  expect(changed.text!.paragraphs.every((p) => p.inlines.length === 0)).toBe(true);
  ui.canvas.text.format({}, { bullet: { kind: "char", char: "•", size: 100000 } });
  const beforeRemoval = ui.canvas.editor.deck;
  ui.canvas.text.format({}, { bullet: { kind: "none" } });
  const cleared = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  if (cleared.type !== "shape") throw new Error("本文枠がありません");
  expect(cleared.text!.paragraphs.map((p) => p.level)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8]);
  // 解除後も選んだ階層を保持し、本文を元の記号位置へ戻す。
  expect(cleared.text!.paragraphs[2]).toMatchObject({ bullet: { kind: "none" }, marginLeft: 457200, indent: 0 });
  ui.canvas.editor.undo();
  expect(ui.canvas.editor.deck).toEqual(beforeRemoval);
});

it("applies a layout chosen from a list opened before others changed the document, unless the slide or the layout is gone", () => {
  const root = setup();
  const picker = () => {
    openLayouts(root);
    return root.querySelector<HTMLDialogElement>('dialog[aria-label="レイアウトを変更"]')!;
  };
  const first = picker();
  ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "By others" } }] });
  choose(first, "適用: 標準 / タイトル");
  expect(ui.canvas.editor.deck.slides[0]).toMatchObject({ notes: "By others", masterLayoutId: "l" });
  const second = picker();
  ui.canvas.editor.transact({
    operations: [
      { type: "insertSlide", index: 1, slide: createSlide("other") },
      { type: "deleteSlide", slideId: "s" },
    ],
  });
  const before = ui.canvas.editor.deck;
  choose(second, "適用: 標準 / タイトル");
  expect(ui.notice?.text).toBe("レイアウトを変更できませんでした。対象がなくなりました。選び直してから、もう一度試してください。");
  // Outside of a modal dialog, nothing can be reached.
  expect(second.querySelector(".pg-notice-error .pg-notice-close")).not.toBeNull();
  second.close();
  expect(root.querySelector(".pg-workspace .pg-notice-error")).not.toBeNull();
  expect(ui.canvas.editor.deck).toBe(before);
});

it("leaves every dialog when another document opens, so that nothing goes into that document", () => {
  const root = setup();
  const other = () => {
    const deck = createDeck();
    deck.masters![0]!.name = "Other";
    return deck;
  };
  for (const [open, name] of [
    ["マスターを編集", "マスター編集"],
    ["レイアウトから追加", "レイアウトから追加"],
  ] as const) {
    button(root, open).click();
    const dialog = root.querySelector<HTMLDialogElement>(`dialog[open][aria-label="${name}"]`)!;
    if (name === "マスター編集") button(dialog, "マスターを追加").click();
    ui.replaceDocument(other(), {});
    expect(root.querySelector("dialog[open]"), name).toBeNull();
  }
  expect(ui.canvas.editor.deck.masters!.map((master) => master.name)).toEqual(["Other"]);

  // An update of the same document leaves the person's work in the dialog.
  button(root, "マスターを編集").click();
  const dialog = root.querySelector<HTMLDialogElement>('dialog[open][aria-label="マスター編集"]')!;
  button(dialog, "マスターを追加").click();
  ui.replaceDocument(ui.canvas.editor.deck, {}, { preserveView: true });
  button(dialog, "変更を保存して終了").click();
  expect(ui.canvas.editor.deck.masters!.map((master) => master.name)).toEqual(["Other", "新しいマスター"]);
});

describe("saves the masters when others changed what the person's work refers to", () => {
  let root: HTMLElement, dialog: HTMLDialogElement;
  const second = "レイアウト: 二つ目のレイアウト";
  beforeEach(() => {
    root = setup();
    const { editor } = ui.canvas;
    const master = { ...editor.deck.masters![0]!, id: "m2", name: "二つ目", elements: [masterPlaceholder("t2", "title")] };
    editor.transact({ operations: upsertSlideMaster(editor.deck, master) });
    editor.transact({ operations: createMasterLayout(editor.deck, "m2", "l2", "二つ目のレイアウト") });
    // Saving once stores the master with its text styles, so that opening it again changes nothing in it.
    const first = open(root);
    choose(first, "マスター: 二つ目");
    color(first, "#123456");
    button(first, "変更を保存して終了").click();
    dialog = open(root);
  });
  const others = (run: (deck: Deck) => Operation[]) => {
    const { editor } = ui.canvas;
    expect(editor.transact({ operations: run(editor.deck), origin: "external" }).ok).toBe(true);
  };
  const save = () => {
    button(dialog, "変更を保存して終了").click();
    expect(dialog.open).toBe(false);
    const { masters, masterLayouts, defaultMasterLayoutId } = ui.canvas.editor.deck;
    return [masters!.map(({ id }) => id), masterLayouts!.map(({ id }) => id), defaultMasterLayoutId];
  };

  it("keeps the master of a layout that the person changed", () => {
    choose(dialog, second);
    button(dialog, "入力枠を追加").click();
    others((deck) => deleteSlideMaster(deck, "m2"));
    expect(save()).toEqual([["m", "m2"], ["l", "l2"], undefined]);
  });
  it("keeps the layout that the person made the default", () => {
    choose(dialog, second);
    originalAction(dialog, "追加時の既定に設定");
    others((deck) => deleteMasterLayout(deck, "l2"));
    expect(save()).toEqual([["m", "m2"], ["l", "l2"], "l2"]);
  });
  it("keeps a layout that the person deleted and others use", () => {
    choose(dialog, second);
    originalAction(dialog, "レイアウトを削除");
    others((deck) => addSlide(deck, "by-the-agent", 1, "l2"));
    expect(save()).toEqual([["m", "m2"], ["l", "l2"], undefined]);
  });
  it("keeps a master that the person deleted and others use", () => {
    choose(dialog, "マスター: 二つ目");
    originalAction(dialog, "マスターを削除（配下のレイアウトを含む）");
    others((deck) => setDefaultMasterLayout(deck, "l2"));
    expect(save()).toEqual([["m", "m2"], ["l", "l2"], "l2"]);
  });
});

it("tells of a failure in the editor of the masters above its dialog, and keeps it when the dialog closes", async () => {
  const root = setup();
  button(root, "マスターを編集").click();
  const dialog = root.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
  const data = new DataTransfer();
  data.items.add(new File(["broken"], "clipboard.png", { type: "image/png" }));
  dialog.querySelector(".pg-canvas")!.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data }));
  await vi.waitFor(() => expect(ui.notice?.text).toContain("画像を貼り付けられませんでした"));
  expect(dialog.querySelectorAll(".pg-notice")).toHaveLength(1);
  // Only a child of the dialog itself lies above all of it.
  expect(dialog.querySelector(":scope > .pg-notices > .pg-notice-error")).not.toBeNull();
  dialog.close();
  expect(root.querySelector(".pg-workspace > .pg-notices > .pg-notice-error")).not.toBeNull();
});

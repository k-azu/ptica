// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createImage, createShape, createSlide } from "@ptica/extension-office/model";
import { afterEach, describe, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
  vi.useRealTimers();
  vi.unstubAllGlobals();
});
function setup() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(
    createSlide("first"),
    createSlide("second", [
      createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000)),
      createImage("image", "asset", createFrame(2000000, 0, 1000000, 1000000)),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, images: { asset: new Uint8Array([1, 2, 3]) } });
  ui.canvas.selectSlide(1);
  ui.canvas.select(["shape"]);
  return root;
}

function observeThumbnails() {
  vi.useFakeTimers();
  let notify: IntersectionObserverCallback | undefined;
  vi.stubGlobal(
    "IntersectionObserver",
    class {
      constructor(callback: IntersectionObserverCallback) {
        notify = callback;
      }
      observe() {}
      unobserve() {}
      disconnect() {}
    },
  );
  return (target: Element, visible: boolean) =>
    notify?.(
      [{ target: target.querySelector(".pg-thumb-frame")!, isIntersecting: visible } as IntersectionObserverEntry],
      {} as IntersectionObserver,
    );
}

it("draws thumbnails that were never shown in idle time, and showing them again reuses the unchanged DOM", () => {
  const visibility = observeThumbnails();
  const root = setup();
  const thumb = root.querySelector('.pg-thumb[data-slide-id="second"]')!;
  visibility(thumb, false);
  // Opening a deck draws its thumbnails in idle time, not before the editor shows.
  expect(thumb.querySelector("img")).toBeNull();
  vi.advanceTimersByTime(0);
  const image = thumb.querySelector("img")!;
  expect(image).not.toBeNull();
  visibility(thumb, false);
  expect(thumb.querySelector("img")).toBe(image);
  visibility(thumb, true);
  expect(thumb.querySelector("img")).toBe(image);
  vi.advanceTimersByTime(200);
  expect(thumb.querySelector("img")).toBe(image);
  ui.replaceDocument(createEmptyDeck(), {});
  expect(thumb.querySelector("img")).toBeNull();
});

it("draws a thumbnail at once when it comes into view before idle time", () => {
  const visibility = observeThumbnails();
  const root = setup();
  const thumb = root.querySelector('.pg-thumb[data-slide-id="second"]')!;
  expect(thumb.querySelector("img")).toBeNull();
  visibility(thumb, true);
  const image = thumb.querySelector("img");
  expect(image).not.toBeNull();
  // A drawn thumbnail is kept; idle time and later visibility do not draw it again.
  vi.advanceTimersByTime(200);
  visibility(thumb, true);
  expect(thumb.querySelector("img")).toBe(image);
});

it("draws every thumbnail in idle time after opening a deck, and one wait applies an update to all", () => {
  vi.useFakeTimers();
  const root = setup();
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 20 }, (_, i) =>
    createSlide(`slide-${i}`, [createShape(`shape-${i}`, "rect", createFrame(0, 0, 1000000, 1000000))]),
  );
  ui.replaceDocument(deck, {});
  vi.advanceTimersByTime(0);
  expect(root.querySelectorAll(".pg-thumb [data-element-id]")).toHaveLength(20);
  const received = JSON.parse(JSON.stringify(ui.canvas.editor.deck));
  for (const slide of received.slides) slide.elements[0].frame.x = 200000;
  ui.replaceDocument(received, {}, { preserveView: true });
  vi.advanceTimersByTime(150);
  for (const shape of root.querySelectorAll<HTMLElement>(".pg-thumb [data-element-id]")) {
    expect(shape.style.left).not.toBe("0px");
  }
});

it("非表示中もサムネイルを更新し、再表示を待たずに変更を反映する", () => {
  const visibility = observeThumbnails();
  const root = setup();
  const thumb = root.querySelector('.pg-thumb[data-slide-id="second"]')!;
  visibility(thumb, false);
  vi.advanceTimersByTime(200);
  const image = thumb.querySelector("img")!;
  const shape = thumb.querySelector<HTMLElement>('[data-element-id="shape"]')!;
  const left = shape.style.left;
  visibility(thumb, false);
  const received = JSON.parse(JSON.stringify(ui.canvas.editor.deck));
  received.slides[1].elements[0].frame.x = 200000;
  ui.replaceDocument(received, { asset: new Uint8Array([4, 5, 6]) }, { preserveView: true });
  vi.advanceTimersByTime(200);
  const updatedImage = thumb.querySelector("img")!;
  expect(updatedImage.src).not.toBe(image.src);
  expect(thumb.querySelector<HTMLElement>('[data-element-id="shape"]')!.style.left).not.toBe(left);
  visibility(thumb, true);
  expect(thumb.querySelector("img")).toBe(updatedImage);
  ui.dispose();
  expect(thumb.querySelector("img")).toBeNull();
});
describe("ホスト文書の同期", () => {
  it("現在のページ・選択・サムネイル・未変更画像を維持して更新する", () => {
    const root = setup();
    const slide = root.querySelector<HTMLElement>(".pg-canvas .cx-slide")!;
    const image = slide.querySelector("img")!;
    const thumbs = [...root.querySelectorAll(".pg-thumb")];
    const received = JSON.parse(JSON.stringify(ui.canvas.editor.deck));
    received.slides[1].elements[0].frame.x = 200000;
    const visited: string[] = [];
    ui.canvas.subscribe((change) => visited.push(`${change.kind}:${slide.dataset.slideId}`));
    ui.replaceDocument(received, { asset: new Uint8Array([1, 2, 3]) }, { preserveView: true });
    // Subscribers never see the first page or the old document drawn in between.
    expect(visited).toEqual(["replace:second", "view:second"]);
    expect(ui.canvas.state.slideIndex).toBe(1);
    expect(ui.canvas.state.selection).toEqual(["shape"]);
    expect(slide.querySelector("img")).toBe(image);
    expect([...root.querySelectorAll(".pg-thumb")]).toEqual(thumbs);
    expect(slide.querySelector<HTMLElement>('[data-element-id="shape"]')!.style.left).not.toBe("0px");
    expect(ui.canvas.editor.canUndo).toBe(false);
    ui.replaceDocument(received, { asset: new Uint8Array([1, 2, 3]) });
    expect(ui.canvas.state.slideIndex).toBe(0);
    expect(ui.canvas.state.selection).toEqual([]);
  });
  it("同じアセットIDでも画像データが変わればURLと描画を更新する", () => {
    const root = setup();
    const image = root.querySelector<HTMLImageElement>(".pg-canvas img")!;
    ui.replaceDocument(ui.canvas.editor.deck, { asset: new Uint8Array([4, 5, 6]) }, { preserveView: true });
    expect(root.querySelector<HTMLImageElement>(".pg-canvas img")!.src).not.toBe(image.src);
    expect(ui.canvas.images.bytes("asset")).toEqual(new Uint8Array([4, 5, 6]));
  });
  it("ページが消えた場合は隣のページへ移り、別文書を開く場合は先頭へ戻る", () => {
    setup();
    const deck = JSON.parse(JSON.stringify(ui.canvas.editor.deck));
    deck.slides.push(createSlide("third"));
    deck.slides.splice(0, 1);
    ui.replaceDocument(deck, { asset: new Uint8Array([1, 2, 3]) }, { preserveView: true });
    expect(ui.canvas.state.slideIndex).toBe(0);
    expect(ui.canvas.state.selection).toEqual(["shape"]);
    deck.slides.splice(0, 1);
    ui.replaceDocument(deck, { asset: new Uint8Array([1, 2, 3]) }, { preserveView: true });
    expect(ui.canvas.state.selection).toEqual([]);
    expect(ui.canvas.state.slideIndex).toBe(0);
    expect(ui.canvas.editor.deck.slides[ui.canvas.state.slideIndex]!.id).toBe("third");
    ui.replaceDocument(createEmptyDeck(), {});
    expect(ui.canvas.state.slideIndex).toBe(0);
    expect(ui.canvas.state.selection).toEqual([]);
  });
});

it("標準UIを破棄した後に、予約済みの文書名変更を実行しない", async () => {
  const root = document.createElement("div");
  const next = document.createElement("button");
  document.body.append(root, next);
  const rename = vi.fn(async (name: string) => name);
  ui = new StandardEditor(root, {
    deck: createEmptyDeck(),
    title: "資料",
    files: { owner: "editor", rename, save: vi.fn() },
  });
  root.querySelector<HTMLButtonElement>('[aria-label="文書名を変更"]')!.click();
  const input = root.querySelector<HTMLInputElement>(".pg-title-input")!;
  input.value = "破棄後に確定しない";
  next.focus();
  ui.dispose();
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(rename).not.toHaveBeenCalled();
});

it.each([false, true])("文書名の確定待ちは別文書への切替だけで取り消す（preserveView=%s）", async (preserveView) => {
  const root = document.createElement("div");
  const next = document.createElement("button");
  document.body.append(root, next);
  let activeDocument = "folder-a/資料.ptica";
  const rename = vi.fn(async (name: string) => {
    expect(activeDocument).toBe("folder-a/資料.ptica");
    return name;
  });
  ui = new StandardEditor(root, {
    deck: createEmptyDeck(),
    title: "資料",
    files: { owner: "editor", rename, save: vi.fn() },
  });
  root.querySelector<HTMLButtonElement>('[aria-label="文書名を変更"]')!.click();
  const input = root.querySelector<HTMLInputElement>(".pg-title-input")!;
  input.value = "旧文書の入力";
  next.focus();
  if (!preserveView) activeDocument = "folder-b/資料.ptica";
  ui.replaceDocument(createEmptyDeck(), {}, { preserveView });
  ui.setFileState({ title: "資料" });
  await new Promise((resolve) => setTimeout(resolve, 0));
  if (preserveView) {
    expect(rename).toHaveBeenCalledExactlyOnceWith("旧文書の入力");
    expect(ui.documentTitle).toBe("旧文書の入力");
  } else {
    expect(rename).not.toHaveBeenCalled();
    expect(ui.documentTitle).toBe("資料");
    expect(input.hidden).toBe(true);
    expect(input.value).toBe("資料");
  }
});

// @vitest-environment happy-dom
// What the view shows of the changes that agents make, which only the extension host keeps: the list, a comparison drawn
// from historical snapshots and images, and version-checked requests for ordinary Undo.
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { beforeAll, beforeEach, expect, it, vi } from "vitest";
import { connectView, ExtensionHost, settle } from "../../../tests/fixtures/extension-host.ts";
import { snapshot } from "./open-documents.ts";

const box = (id: string, text: string) =>
  createTextBox(id, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));
const deck = () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [box("a", "Hello")]), createSlide("s2", [box("b", "Second")]), createSlide("s3", [box("c", "Third")]));
  return deck;
};
const host = new ExtensionHost();
const button = (scope: string, label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>(`${scope} button`)].find((b) => b.textContent === label)!;
const closeNotice = () => document.querySelector<HTMLElement>(".pg-notice-close");
const text = (id: string, value: string) => ({ type: "setPlainText", elementId: id, text: value });
/** The figures of the comparison in words: their caption and the text of their slide. */
const figures = () => [...document.querySelectorAll(".pg-compare-figure")].map((figure) => figure.textContent!.replaceAll("\u200b", ""));

// Loading the view with the Office extension and drawing its canvas in happy-dom takes about a second alone, and several
// times that under the concurrent load of a full check.
beforeAll(async () => {
  connectView(host);
  document.body.innerHTML = '<div id="app"></div><div id="error"></div>';
  await host.open(deck());
  await import("./webview.ts");
  await vi.waitFor(() => expect(document.querySelector(".pg-changes")).not.toBeNull(), { timeout: 20_000 });
}, 30_000);

beforeEach(async () => {
  // A failure stays until the person closes it.
  while (closeNotice()) closeNotice()!.click();
  await host.open(deck());
  host.post({ kind: "state", state: snapshot(host.model, host.panel, true) });
  host.post({ kind: "changes" });
  await settle();
  expect(document.querySelector(".pg-change-card")).toBeNull();
  host.requests.length = 0;
});

it("shows a change that arrives, compares it with the document without it, and follows the document", async () => {
  await host.write([text("a", "By the agent"), text("b", "By the agent")]);
  await settle();
  expect(document.querySelector(".pg-notice-text")!.textContent).toBe("「Agent」を反映しました");
  expect([...document.querySelectorAll<HTMLElement>(".pg-thumb[data-unseen]")].map((thumb) => thumb.dataset.slideId)).toEqual(["s2"]);
  button(".pg-change-card", "確認する").click();
  await settle();
  expect(figures().slice(0, 2)).toEqual(["変更前Hello", "変更後By the agent"]);
  // The person's undo in VS Code changes the document under the comparison.
  host.edits[--host.done]!.undo();
  await settle();
  expect(figures().slice(0, 2)).toEqual(["変更前Hello", "変更後By the agent"]);
  host.edits[host.done++]!.redo();
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["By the agent", "By the agent"]);
  button(".pg-compare-details", "閉じる").click();
});

it("draws an image that only the document without the change uses", async () => {
  const asset = { id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 8, pixelHeight: 4 } as const;
  host.model.images.photo = new Uint8Array([137, 80, 78, 71]);
  const picture = createImage("picture", "photo", createFrame(0, 0, 800000, 400000));
  await host.commit([
    { type: "insertAsset", index: 0, asset },
    { type: "insertElement", slideId: "s3", parentId: null, index: 1, element: picture },
  ]);
  await host.write([
    { type: "deleteElement", elementId: "picture" },
    { type: "deleteAsset", assetId: "photo" },
  ]);
  await settle();
  button(".pg-change-card", "確認する").click();
  await settle();
  const [before, now] = [...document.querySelectorAll(".pg-compare-figure")].map((figure) => figure.querySelector("img"));
  expect(before?.src).toMatch(/^(blob|data):/);
  expect(now).toBeNull();
  button(".pg-compare-details", "閉じる").click();
});

it("routes the latest notice through ordinary host undo", async () => {
  await host.write([text("b", "By the agent")]);
  await settle();
  button(".pg-notice", "元に戻す").click();
  await settle();
  expect(host.text("b")).toBe("Second");
  expect(host.requests).toContain("undoLatest");
});

it("does not undo a local edit queued before a stale notice click", async () => {
  await host.write([text("b", "By the agent")]);
  await settle();
  const undo = button(".pg-notice", "元に戻す");
  document.querySelector<HTMLButtonElement>('.pg-slide-actions button[aria-label="スライドを追加"]')!.click();
  undo.click();
  await settle();
  expect([host.text("b"), host.session.editor.deck.slides.length]).toEqual(["By the agent", 4]);
  expect(document.querySelector(".pg-notice-text")!.textContent).toContain("AI の変更を元に戻せませんでした");
});

it("tells of a change of the file once for all of its writes, and keeps the slide, the zoom and the selection that is left", async () => {
  const place = () => ({
    slide: document.querySelector<HTMLElement>('.pg-slide-marker[aria-current="true"]')?.dataset.slideId,
    zoom: document.querySelector<HTMLSelectElement>(".pg-zoom select")!.value,
    selected: document.querySelector('.pg-selection[data-element-id="b"]') !== null,
  });
  document.querySelector<HTMLButtonElement>('.pg-slide-marker[data-slide-id="s2"]')!.click();
  const zoom = document.querySelector<HTMLSelectElement>(".pg-zoom select")!;
  zoom.value = "2";
  zoom.dispatchEvent(new Event("change", { bubbles: true }));
  const target = document.querySelector('.pg-canvas [data-element-id="b"]')!;
  for (const type of ["pointerdown", "pointerup"])
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: 5, clientY: 5 }));
  await settle();
  const before = place();
  expect(before).toEqual({ slide: "s2", zoom: "2", selected: true });
  const outside = deck();
  outside.slides[0]!.notes = "By Git";
  await host.changeFile(outside);
  outside.slides[0]!.notes = "By Git, again";
  await host.changeFile(outside);
  await settle();
  expect(host.session.editor.deck.slides[0]!.notes).toBe("By Git, again");
  expect([...document.querySelectorAll(".pg-notice-text")].map((node) => node.textContent)).toEqual(["ファイルの変更を読み込みました"]);
  expect(place()).toEqual(before);

  // Without the element nothing is selected, and without the slide the one in its place shows.
  outside.slides[1]!.elements = [];
  await host.changeFile(outside);
  await settle();
  expect(place()).toEqual({ ...before, selected: false });
  outside.slides.splice(1, 1);
  await host.changeFile(outside);
  await settle();
  expect(place().slide).toBe("s3");
});

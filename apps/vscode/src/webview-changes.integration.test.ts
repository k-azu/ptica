// @vitest-environment happy-dom
// What the view shows of the changes that agents make, which only the extension host keeps: the list, a comparison drawn
// from the operations and the images that the host sends, and the requests that take a change back.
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
import { connectView, ExtensionHost } from "../../../tests/fixtures/extension-host.ts";
import { snapshot } from "./open-documents.ts";

const box = (id: string, text: string) =>
  createTextBox(id, createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun(text)])]));
const deck = () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [box("a", "Hello")]), createSlide("s2", [box("b", "Second")]), createSlide("s3", [box("c", "Third")]));
  return deck;
};
const host = new ExtensionHost();
/** Lets every message on its way arrive and every reply come back. */
const settle = () => new Promise((resolve) => setTimeout(resolve, 120));
const button = (scope: string, label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>(`${scope} button`)].find((b) => b.textContent === label)!;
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
  expect(figures().slice(0, 2)).toEqual(["変更前Hello", "今By the agent"]);
  // The person's undo in VS Code changes the document under the comparison.
  host.edits[--host.done]!.undo();
  await settle();
  expect(figures().slice(0, 2)).toEqual(["変更前Hello", "今Hello"]);
  host.edits[host.done++]!.redo();
  await settle();
  button(".pg-compare-card", "このスライドを元に戻す").click();
  await settle();
  expect([host.text("a"), host.text("b")]).toEqual(["Hello", "By the agent"]);
  expect(figures()[1]).toBe("今Hello");
  button(".pg-compare-details", "閉じる").click();
});

it("compares again when the document changed while the reply was on its way", async () => {
  await host.write([text("a", "By the agent")]);
  await settle();
  const compare = host.session.changes.compare.bind(host.session.changes);
  const spy = vi.spyOn(host.session.changes, "compare").mockImplementationOnce((id) => {
    const reply = compare(id);
    void host.commit([{ type: "setSlideProps", slideId: "s1", props: { notes: "since" } }]);
    return reply;
  });
  button(".pg-change-card", "確認する").click();
  // The change reaches the view before the reply that was made for the version before it.
  await settle();
  expect(spy.mock.results.at(-1)!.value).toMatchObject({ version: host.session.editor.version });
  expect(document.querySelector<HTMLElement>("#app")!.dataset.comparing).toBeDefined();
  expect(figures()[1]).toBe("今By the agent");
  spy.mockRestore();
  button(".pg-compare-details", "閉じる").click();
});

it("says that the comparison failed when the replies never match the document", async () => {
  await host.write([text("a", "By the agent")]);
  await settle();
  const compare = host.session.changes.compare.bind(host.session.changes);
  const spy = vi.spyOn(host.session.changes, "compare").mockImplementation((id) => {
    const comparison = compare(id);
    return comparison && { ...comparison, version: comparison.version - 1 };
  });
  const log = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    button(".pg-change-card", "確認する").click();
    await vi.waitFor(() =>
      expect(document.querySelector(".pg-notice-text")!.textContent).toBe("変更を表示できませんでした。もう一度お試しください。"),
    );
  } finally {
    // The next replies match again, also for the test after a failure here.
    spy.mockRestore();
    log.mockRestore();
  }
  button(".pg-change-card", "確認する").click();
  await settle();
  expect(figures()[1]).toBe("今By the agent");
  expect(document.querySelector(".pg-notice-text")?.textContent).not.toBe("変更を表示できませんでした。もう一度お試しください。");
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

it("sends what the person did before it takes a change back, as a step of its own", async () => {
  await host.write([text("b", "By the agent")]);
  await settle();
  // A button of the editor changes the document in the view, and the next press comes before the host has it.
  document.querySelector<HTMLButtonElement>('.pg-slide-actions button[aria-label="スライドを追加"]')!.click();
  button(".pg-change-card", "元に戻す").click();
  await settle();
  expect(host.requests.filter((method) => ["transact", "revertChange"].includes(method))).toEqual(["transact", "revertChange"]);
  expect([host.text("b"), host.session.editor.deck.slides.length]).toEqual(["Second", 4]);
  expect(document.querySelector(".pg-change-card")!.hasAttribute("data-taken-back")).toBe(true);
  host.edits[--host.done]!.undo();
  await settle();
  expect([host.text("b"), host.session.editor.deck.slides.length]).toEqual(["By the agent", 4]);
});

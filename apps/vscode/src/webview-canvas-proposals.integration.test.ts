// @vitest-environment happy-dom
// The canvas layout has no review screen, so a proposal that arrives leaves the view as it is: the host's next change
// still arrives as a patch, without the full document again and without measuring the proposal (D5).
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";

const sent: { kind: string; id?: number; method?: string; extensions?: unknown }[] = [];
Object.assign(globalThis, { acquireVsCodeApi: () => ({ postMessage: (message: (typeof sent)[number]) => sent.push(message) }) });
const receive = (data: unknown) => window.dispatchEvent(new MessageEvent("message", { data }));
const requests = (method: string) => sent.filter((m) => m.kind === "request" && m.method === method);
async function reply(method: string, value: (request: (typeof sent)[number]) => unknown) {
  await vi.waitFor(() => expect(requests(method).length).toBeGreaterThan(0));
  const request = requests(method)[0]!;
  receive({ kind: "reply", id: request.id, value: value(request) });
}

// Loading the view with the Office extension and drawing its canvas in happy-dom takes about a second alone, and several
// times that under the concurrent load of a full check.
it("takes the host's next change as a patch while a proposal waits in the canvas layout", { timeout: 20_000 }, async () => {
  // happy-dom has no font loading, which the view watches to draw again.
  Object.defineProperty(document, "fonts", { value: Object.assign(new EventTarget(), { ready: Promise.resolve() }), configurable: true });
  document.body.dataset.layout = "canvas";
  document.body.innerHTML = '<div id="app"></div><div id="error"></div>';
  await import("./webview.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const proposals = { items: [], rebuild: [], history: [] };
  await reply("state", (request) => ({
    deck,
    version: 1,
    images: {},
    accepting: null,
    extensions: request.extensions,
    title: "deck.ptica",
    dirty: false,
    proposals,
  }));
  await reply("ready", () => true);
  await vi.waitFor(() => expect(document.querySelector(".pg-canvas")).not.toBeNull());

  // A proposal measured on a version the view has not reached yet, then that version.
  receive({ kind: "proposal", id: "p1", label: "ノート", version: 2, review: null, images: {} });
  receive({
    kind: "patch",
    patch: { baseVersion: 1, version: 2, operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "x" } }], images: {} },
  });
  receive({
    kind: "patch",
    patch: { baseVersion: 2, version: 3, operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "y" } }], images: {} },
  });
  await new Promise((resolve) => setTimeout(resolve, 50));
  expect(requests("state")).toHaveLength(1);
  expect(requests("showProposal")).toHaveLength(0);
});

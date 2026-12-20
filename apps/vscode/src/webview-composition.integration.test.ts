// @vitest-environment happy-dom
// The webview keeps a document that the extension host sends while text is being composed, and shows it once the
// composition ends. A timer waits for the end only while a document waits, so an idle view does no work.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterAll, expect, it, vi } from "vitest";

/** The intervals that run, by their delays. */
const intervals = new Map<unknown, number | undefined>();
const setInterval = globalThis.setInterval;
const clearInterval = globalThis.clearInterval;
vi.spyOn(globalThis, "setInterval").mockImplementation(((handler: () => void, delay?: number) => {
  const id = setInterval(handler, delay);
  intervals.set(id, delay);
  return id;
}) as typeof globalThis.setInterval);
vi.spyOn(globalThis, "clearInterval").mockImplementation((id) => {
  intervals.delete(id);
  clearInterval(id);
});
afterAll(() => {
  for (const id of intervals.keys()) clearInterval(id as ReturnType<typeof setInterval>);
  vi.restoreAllMocks();
});

const sent: { kind: string; id?: number; method?: string; extensions?: unknown }[] = [];
Object.assign(globalThis, { acquireVsCodeApi: () => ({ postMessage: (message: (typeof sent)[number]) => sent.push(message) }) });

function deck(text: string) {
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun(text)])]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 3000000, 1000000), body)]));
  return deck;
}
const receive = (data: unknown) => window.dispatchEvent(new MessageEvent("message", { data }));
/** Answers the first request of the method that the view sent. */
async function reply(method: string, value: (request: (typeof sent)[number]) => unknown) {
  await vi.waitFor(() => expect(sent.some((m) => m.kind === "request" && m.method === method)).toBe(true));
  const request = sent.find((m) => m.kind === "request" && m.method === method)!;
  receive({ kind: "reply", id: request.id, value: value(request) });
}

// Loading the view with the Office extension and drawing its canvas in happy-dom takes about a second alone, and several
// times that under the concurrent load of a full check.
it("runs a timer only while a document from the host waits for a composition to end", { timeout: 20_000 }, async () => {
  // happy-dom has no font loading, which the view watches to draw again.
  Object.defineProperty(document, "fonts", { value: Object.assign(new EventTarget(), { ready: Promise.resolve() }), configurable: true });
  document.body.dataset.layout = "canvas";
  document.body.innerHTML = '<div id="app"></div><div id="error"></div>';
  await import("./webview.ts");
  let extensions: unknown;
  const snapshot = (version: number, text: string) => ({
    deck: deck(text),
    version,
    images: {},
    accepting: null,
    extensions,
    title: "deck.ptica",
    dirty: false,
    proposals: [],
  });
  await reply("state", (request) => {
    extensions = request.extensions;
    return snapshot(1, "before");
  });
  await reply("ready", () => true);
  // The drawn text ends with a zero-width space that keeps an empty line's height.
  const text = () => document.querySelector('[data-element-id="t"] .cx-text')?.textContent?.replace("\u200b", "");
  await vi.waitFor(() => expect(text()).toBe("before"));
  expect([...intervals.values()]).not.toContain(30);

  const surface = document.querySelector<HTMLElement>(".pg-canvas")!;
  const target = document.querySelector('[data-element-id="t"]')!;
  for (const type of ["pointerdown", "pointerup"])
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, button: 0, pointerId: 1, clientX: 5, clientY: 5 }));
  surface.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  const editable = document.querySelector('[contenteditable="true"]')!;
  editable.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  receive({ kind: "state", state: snapshot(2, "after") });
  expect([...intervals.values()]).toContain(30);

  editable.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "" }));
  await vi.waitFor(() => expect(text()).toBe("after"));
  expect([...intervals.values()]).not.toContain(30);
});

// @vitest-environment happy-dom
// The view says that an agent waits for the person, as the requests of the extension host tell it.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeAll, expect, it, vi } from "vitest";
import { connectView, ExtensionHost, settle } from "../../../tests/fixtures/extension-host.ts";

const host = new ExtensionHost();
const shape = () => document.querySelector<HTMLElement>('.pg-canvas .cx-element[data-element-id="a"]')!;
const pointer = (type: string, x: number) =>
  shape().dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10 }));
const status = () => document.querySelector(".pg-agent-status")!.textContent;
const WAITS = "AI が入力の終わりを待っています";

// Loading the view with the Office extension takes about a second alone, and several times that beside other checks.
beforeAll(async () => {
  connectView(host);
  document.body.innerHTML = '<div id="app"></div>';
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("Hello")])]);
  deck.slides.push(createSlide("s1", [createTextBox("a", createFrame(0, 0, 3000000, 1000000), body)]));
  await host.open(deck);
  await import("./webview.ts");
  await vi.waitFor(() => expect(shape()).not.toBeNull(), { timeout: 20_000 });
}, 30_000);

// What the person dragged is still on its way to the host when a test ends.
afterEach(settle);

/** Starts a drag, which lasts while `during` runs. */
async function dragging(during: () => Promise<void>): Promise<void> {
  pointer("pointerdown", 10);
  pointer("pointermove", 60);
  await during();
  pointer("pointerup", 60);
}

it("says it from the request of an agent until the drag ends", async () => {
  let written: Promise<string>;
  await dragging(async () => {
    await settle();
    expect(status()).toBe("");
    written = host.write([{ type: "setSpeakerNotes", slideId: "s1", text: "By the agent" }]);
    await settle();
    expect(status()).toBe(WAITS);
    expect(host.session.editor.deck.slides[0]!.notes).toBe("");
  });
  await written!;
  await settle();
  expect(status()).toBe("");
  expect(host.session.editor.deck.slides[0]!.notes).toBe("By the agent");
});

it("says nothing when no agent asks: the export of the person waits, and an agent that need not wait gets its answer", async () => {
  let exported: Promise<unknown>;
  await dragging(async () => {
    exported = host.ask("flush", { agent: false });
    await settle();
    expect(status()).toBe("");
  });
  expect(await exported!).toBe(true);
  expect(await host.ask("flush", { agent: true })).toBe(true);
  expect(status()).toBe("");
});

it("says it until the last of several agents goes on, and no longer once an agent gave up", async () => {
  const now = performance.now.bind(performance);
  let skipped = 0;
  vi.spyOn(performance, "now").mockImplementation(() => now() + skipped);
  await dragging(async () => {
    const early = expect(host.ask("flush", { agent: true })).rejects.toMatchObject({ code: "editor-busy" });
    await settle();
    skipped = 4000;
    const late = expect(host.ask("flush", { agent: true })).rejects.toMatchObject({ code: "editor-busy" });
    await settle();
    skipped = 6000;
    await early;
    expect(status()).toBe(WAITS);
    skipped = 60_000;
    await late;
    expect(status()).toBe("");
  });
  vi.restoreAllMocks();
});

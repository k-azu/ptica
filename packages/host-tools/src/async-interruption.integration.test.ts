// Interleaves an agent's writes, the person's edits, take-backs and reloads from the host with random delays. Every failure
// must be a ToolError, so that a host can tell its cause by code, and the same session must keep working afterwards.
import { createEmptyDeck, createFrame, createShape, createSlide, type Operation, validateDeck } from "@ptica/core/app-api";
import { officeExtension } from "@ptica/extension-office";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { DocumentSession } from "./session.ts";
import { ToolError } from "./tool-error.ts";

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

const delay = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));
const sdk = createSlideSdk(officeExtension);

it("keeps a session usable and its document valid when writes, edits, take-backs and reloads interleave", async () => {
  const rand = rng(1337);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"));
  let refuseWrites = true;
  const session = new DocumentSession(sdk, deck, async (_next, _change, isCurrent) => {
    await delay(Math.floor(rand() * 5));
    // The host refuses some writes, and every write of a document that changed meanwhile.
    return isCurrent() && (!refuseWrites || rand() > 0.15);
  });
  const failed = (error: unknown) => expect(error).toBeInstanceOf(ToolError);

  for (let round = 0; round < 15; round++) {
    const baseVersion = session.editor.version;
    const tasks: Promise<unknown>[] = [
      session
        .run(
          "edit_deck",
          {
            baseVersion,
            title: `Async ${round}`,
            edits: [
              {
                type: "addContent",
                slideId: "s1",
                content: { type: "text", id: `t-${round}`, text: `Round ${round}`, x: 10, y: 10, width: 100, height: 30 },
              },
            ],
          },
          {
            layout: async (deck): Promise<Operation[]> => {
              await delay(Math.floor(rand() * 6));
              const shape = createShape(`t-${round}`, "rect", createFrame(0, 0, 100000, 100000), { name: `t-${round}`, role: "body" });
              return [{ type: "insertElement", slideId: "s1", parentId: null, index: deck.slides[0]!.elements.length, element: shape }];
            },
            measure: async () => {
              await delay(Math.floor(rand() * 5));
              return [];
            },
          },
        )
        .catch(failed),
    ];
    if (rand() < 0.6)
      tasks.push(session.apply([{ type: "setSlideProps", slideId: "s1", props: { notes: `human-${round}` } }], baseVersion).catch(failed));
    const changes = session.changes.list();
    if (changes.length && rand() < 0.5) tasks.push(session.revert(changes[Math.floor(rand() * changes.length)]!.id).catch(failed));
    if (rand() < 0.3) {
      const snapshot = structuredClone(session.editor.deck);
      tasks.push(delay(Math.floor(rand() * 4)).then(() => session.ingest(snapshot)));
    }
    await Promise.all(tasks);
    expect(validateDeck(session.editor.deck).filter((d) => d.severity === "error")).toEqual([]);
  }
  // Nothing stays locked: the same session takes the person's edit and an agent's write.
  refuseWrites = false;
  await session.apply([{ type: "setSlideProps", slideId: "s1", props: { notes: "final" } }], session.editor.version);
  expect(session.editor.deck.slides[0]!.notes).toBe("final");
  const edits = [{ type: "addSlide", id: "last" }];
  const last = await session.run("edit_deck", { baseVersion: session.editor.version, title: "Last", edits });
  expect(last.ok).toBe(true);
  expect(session.editor.deck.slides.map((s) => s.id)).toContain("last");
  expect(session.changes.list().length).toBeGreaterThan(5);
});

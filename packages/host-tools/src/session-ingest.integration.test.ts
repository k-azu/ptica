import { officeExtension } from "@ptica/extension-office";
import { sameJson } from "@ptica/extension-office/app-api";
// VS Code's undo and redo of a .ptica document pass back the decks the session was created with and wrote.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  type Operation,
} from "@ptica/extension-office/model";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it, vi } from "vitest";
import { DocumentSession } from "./session.ts";

const sdk = createSlideSdk(officeExtension);

// Counts the checks of whole documents. The model is otherwise unchanged.
const checks = vi.hoisted(() => ({ count: 0 }));
vi.mock("@ptica/extension-office/model", async (importOriginal) => {
  const model = await importOriginal<typeof import("@ptica/extension-office/model")>();
  return {
    ...model,
    validateDeck: (...args: Parameters<typeof model.validateDeck>) => {
      checks.count++;
      return model.validateDeck(...args);
    },
  };
});

const move = (x: number): Operation[] => [
  { type: "setElementProps", elementId: "at", props: { frame: createFrame(x, 0, 914400, 457200) } },
];

it("takes back the opened and written versions without checking or reading the whole document again", async () => {
  const opened = createEmptyDeck();
  for (const id of ["a", "b", "c"])
    opened.slides.push(
      createSlide(id, [createTextBox(`${id}t`, createFrame(0, 0, 914400, 457200), createTextBody([createParagraph([createTextRun(id)])]))]),
    );
  let reads = 0;
  const watched = new Proxy(opened, {
    get(target, key, receiver) {
      reads++;
      return Reflect.get(target, key, receiver);
    },
  });
  const written: Deck[] = [];
  const session = new DocumentSession(sdk, watched, async (deck) => {
    written.push(deck);
    return true;
  });
  const start = session.editor.deck;
  await session.apply(move(12700), session.editor.version);
  await session.apply(move(25400), session.editor.version);
  const [first, second] = written as [Deck, Deck];
  checks.count = 0;
  reads = 0;

  expect(session.ingest(first)).not.toHaveLength(0);
  expect(sameJson(session.editor.deck, first)).toBe(true);
  // The Editor takes in its own copy of the opened deck.
  expect(session.ingest(watched)).not.toHaveLength(0);
  expect(sameJson(session.editor.deck, start)).toBe(true);
  expect(session.ingest(second)).not.toHaveLength(0);
  expect(sameJson(session.editor.deck, second)).toBe(true);
  expect(checks.count).toBe(0);
  expect(reads).toBe(0);

  // Other decks, such as those parsed from text, are checked as before.
  expect(session.ingest(structuredClone(first))).not.toHaveLength(0);
  expect(checks.count).toBe(1);
  expect(sameJson(session.editor.deck, first)).toBe(true);
});

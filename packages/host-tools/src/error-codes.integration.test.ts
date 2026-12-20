// A host branches on the code of an error from a document session, not on its message. Each error below was a plain Error before.
import { officeExtension } from "@ptica/extension-office";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { DocumentSession } from "./index.ts";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });
const sdk = createSlideSdk(officeExtension);

function session() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("shape", "rect", createFrame(0, 0, 1000000, 1000000))]));
  return new DocumentSession(sdk, deck, async () => true);
}

it("names the code of a document that fails the checks of ingest", () => {
  const host = session();
  const twice = structuredClone(host.editor.deck);
  twice.slides.push(structuredClone(twice.slides[0]!));
  expect(() => host.ingest(twice)).toThrow(coded("invalid-document"));
});

it("names the code of the diagnostic of a change that the Editor refuses during ingest", () => {
  // The Editor checks the extension data of the changed slides. The error names the code of its first diagnostic.
  const host = session();
  const invalid = structuredClone(host.editor.deck);
  Object.assign(invalid.slides[0]!.elements[0]!, {
    geometryExtension: { extension: "ptica.office.geometry", dataVersion: 1, data: { unknown: true } },
  });
  expect(() => host.ingest(invalid)).toThrow(coded("transaction-check"));
});

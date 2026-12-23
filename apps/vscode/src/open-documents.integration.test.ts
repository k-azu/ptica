import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import type { Uri } from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { createModel } from "./open-documents.ts";
import { SlideDocument } from "./slide-document.ts";

const path = { path: "/document.ptica", toString: () => "/document.ptica" } as Uri;
const setNotes = (text: string) => [{ type: "setSpeakerNotes", slideId: "s", text }];

it("refuses a version and a change that an agent kept from before the document was opened again", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  let file = officeSdk.saveDocument(deck, {});
  const open = async () => {
    const document = await SlideDocument.open(path, {
      read: async () => file,
      exists: async () => true,
      write: async (_, bytes) => {
        file = bytes;
      },
      remove: async () => {},
    });
    const { session } = createModel(document);
    const call = async (name: string, input: object) => {
      const outcome = await session.run(name, input);
      return outcome.ok ? (outcome.value as { version: number; changeId?: string }) : { code: outcome.error.body.code };
    };
    return { document, session, call };
  };
  const first = await open();
  const { version } = (await first.call("read_deck", {})) as { version: number };
  const { changeId } = (await first.call("edit_deck", { baseVersion: version, title: "Notes", edits: setNotes("agent") })) as {
    changeId: string;
  };
  await first.session.apply([{ type: "setSlideProps", slideId: "s", props: { notes: "person" } }], version + 1);
  await first.document.save();

  const again = await open();
  // The new session has as many versions as the agent saw in the one before, and a change too.
  const read = (await again.call("read_deck", {})) as { version: number };
  await again.call("edit_deck", { baseVersion: read.version, title: "Notes", edits: setNotes("newer") });
  for (const old of [version, version + 1])
    expect(await again.call("edit_deck", { baseVersion: old, title: "Notes", edits: setNotes("stale") })).toEqual({
      code: "base-unavailable",
    });
  expect(await again.call("revert_change", { changeId })).toEqual({ code: "change-unknown" });
  expect(again.session.editor.deck.slides[0]!.notes).toBe("newer");
});

import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import type { Uri, WebviewPanel } from "vscode";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { createModel, createView, showVersion, viewInUse } from "./open-documents.ts";
import { SlideDocument, type SlideEdit } from "./slide-document.ts";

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
  expect(
    await again.call("edit_deck", { baseVersion: again.session.editor.version, changeId, title: "Old", edits: setNotes("stale") }),
  ).toEqual({ code: "change-unknown" });
  expect(again.session.editor.deck.slides[0]!.notes).toBe("newer");
});

it("returns the committed version from applyViewEdit even if ingest advances the version afterward", async () => {
  const { applyViewEdit } = await import("./view-edit.ts");
  const { ImageTransfer } = await import("./image-transfer.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const file = officeSdk.saveDocument(deck, {});
  const document = await SlideDocument.open(path, {
    read: async () => file,
    exists: async () => true,
    write: async () => {},
    remove: async () => {},
  });
  const model = createModel(document, { initialVersion: 10 });
  const reply = await applyViewEdit(
    model,
    { baseVersion: 10, operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "from view" } }], images: {} },
    { origin: "view" },
  );
  expect(reply.version).toBe(11);

  const transfer = new ImageTransfer();
  const img = new Uint8Array([1, 2, 3]);
  transfer.remember({ a1: img });
  expect(transfer.take({ a1: new Uint8Array([1, 2, 3]) })).toEqual({});
});

it.each([false, true])(
  "undoes in one step what the history shows as the latest change, with a save between its writes: %s",
  async (save) => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s"), createSlide("t"));
    let file = officeSdk.saveDocument(deck, {});
    const document = await SlideDocument.open(path, {
      read: async () => file,
      exists: async () => true,
      write: async (_, bytes) => {
        file = bytes;
      },
      remove: async () => {},
    });
    const model = createModel(document, { initialVersion: 10 });
    const { session } = model;
    const steps: SlideEdit[] = [];
    document.onEdit = (edit, merged) => {
      if (!merged) steps.push(edit);
    };
    document.onRestore = (data) => showVersion(model, data);
    const write = async (baseVersion: number, slideId: string, extra: object = {}) => {
      const edits = [{ type: "setSpeakerNotes", slideId, text: "agent" }];
      const outcome = await session.run("edit_deck", { baseVersion, title: "Notes", edits, ...extra });
      return (outcome as { value: { version: number; changeId: string } }).value;
    };
    const first = await write(10, "s");
    if (save) await document.save();
    await write(first.version, "t", { changeId: first.changeId });
    const [latest] = session.changes.list();
    expect(session.changes.list()).toHaveLength(save ? 2 : 1);
    steps.at(-1)!.undo();
    expect(session.editor.deck).toEqual(session.changes.compare(latest!.id)!.before);
    expect(session.changes.list().map(({ undone }) => undone)).toEqual(save ? [true, false] : [true]);
  },
);

it("shows an edit of one view in the others, and goes to what an undo changed only in the view in use", async () => {
  const { applyViewEdit } = await import("./view-edit.ts");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const file = officeSdk.saveDocument(deck, {});
  const document = await SlideDocument.open(path, {
    read: async () => file,
    exists: async () => true,
    write: async () => {},
    remove: async () => {},
  });
  const model = createModel(document, { initialVersion: 10 });
  const steps: SlideEdit[] = [];
  document.onEdit = (edit, merged) => {
    if (!merged) steps.push(edit);
  };
  document.onRestore = (data) => showVersion(model, data);
  const open = (state: { visible: boolean; active: boolean }) => {
    const posted: { kind: string; patch?: { version: number; restores?: true } }[] = [];
    const panel = { ...state, webview: { postMessage: async (message: (typeof posted)[number]) => posted.push(message) } };
    const view = createView(panel as unknown as WebviewPanel);
    model.views.add(view);
    return { view, panel, patches: () => posted.flatMap(({ patch }) => (patch ? [[patch.version, patch.restores ?? false]] : [])) };
  };
  const left = open({ visible: true, active: false });
  const right = open({ visible: true, active: true });
  expect(viewInUse(model)).toBe(right.view);
  const type = ({ view }: typeof left, notes: string) =>
    applyViewEdit(
      model,
      {
        baseVersion: model.session.editor.version,
        operations: [{ type: "setSlideProps", slideId: "s", props: { notes } }],
        images: {},
        mergeKey: "notes",
      },
      view,
    );
  await type(left, "a");
  await type(left, "ab");
  await type(right, "abc");
  expect(right.patches()).toEqual([
    [11, false],
    [12, false],
  ]);
  expect(left.patches()).toEqual([[13, false]]);
  // The typing of one view does not join the step of the other.
  expect(steps).toHaveLength(2);
  steps[1]!.undo();
  expect(model.session.editor.deck.slides[0]!.notes).toBe("ab");
  expect([left.patches().at(-1), right.patches().at(-1)]).toEqual([
    [14, false],
    [14, true],
  ]);

  // The person went on to another editor, so what they see counts. A view that closes leaves the other one in use.
  right.panel.active = false;
  right.panel.visible = false;
  expect(viewInUse(model)).toBe(left.view);
  model.views.delete(left.view);
  expect(viewInUse(model)).toBe(right.view);
});

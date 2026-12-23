// The trial page starts the concurrent-notes race on the first valid request that would change the support notes.
import { beforeAll, expect, it } from "vitest";
import { templateDeck } from "../../apps/vscode/src/document-template.ts";
import { closedPath, createdPath, documentWorkspace } from "./documents.ts";
import { fixture, humanNote, requestedNote } from "./tasks.ts";

const target = "deck.ptica";
const document = `file:///workspace/${target}`;

beforeAll(async () => {
  // page.ts registers its API on window. These checks use no DOM.
  (globalThis as { window?: unknown }).window = {};
  await import("./page.ts");
});

function start() {
  window.startMcpTrial({ target, documents: [{ path: target, deck: fixture("concurrent-notes") }] });
  return window.mcpTrial;
}
const setNotes = (notes: string, extra: { baseVersion?: number; changeId?: string } = {}) => ({
  document,
  baseVersion: 0,
  title: "Support notes",
  ...extra,
  edits: [{ type: "setSlideProps", slideId: "support", props: { notes } }],
});
const notes = (trial: ReturnType<typeof start>) => trial.current().slides.find((s) => s.id === "support")!.notes;

it("starts the race on an edit that changes the notes", async () => {
  const trial = start();
  const request = setNotes(`${notes(trial)} ${requestedNote}`);
  expect(await trial.humanEdit(request, humanNote)).toBe(true);
  // Nothing read version 0, so no snapshot of it is kept. The runner counts this error as meeting the human edit too.
  expect(await trial.call("edit_deck", request)).toMatchObject({ ok: false, error: { code: "base-unavailable" } });
});

it("starts the race on a later write that changes the notes, also in a change that kept them", async () => {
  const trial = start();
  const original = notes(trial);
  const first = {
    ...setNotes(original),
    edits: [{ type: "setSlideProps", slideId: "appendix", props: { notes: "Checked." } }],
  };
  expect(await trial.humanEdit(first, humanNote)).toBe(false);
  const made = await trial.call("edit_deck", first);
  if (!made.ok) throw new Error(`The first write failed: ${JSON.stringify(made.error)}`);
  const { changeId } = made.value as { changeId: string };
  const second = setNotes(`${original} ${requestedNote}`, { baseVersion: 1, changeId });
  expect(await trial.humanEdit(second, humanNote)).toBe(true);
  expect(notes(trial)).toBe(`${original} ${humanNote}`);
  expect(await trial.call("edit_deck", second)).toMatchObject({ ok: false, error: { code: "edit-conflict" } });
  expect(trial.changes()).toEqual([{ id: changeId, writes: 1 }]);
});

it("keeps the race for a later request when an edit is not valid", async () => {
  const trial = start();
  const wrong = { ...setNotes(""), edits: [{ type: "setSlideProps", slideId: "support", props: { notes: 42 } }] };
  expect(await trial.humanEdit(wrong, humanNote)).toBe(false);
  expect(trial.version()).toBe(0);
});

it("keeps a closed document from being read until open_document opens it", async () => {
  window.startMcpTrial(documentWorkspace("closed-document", fixture("closed-document")));
  const trial = window.mcpTrial;
  const closed = `file:///workspace/${closedPath}`;
  const listed = await trial.call("list_documents", {});
  expect(listed).toMatchObject({
    ok: true,
    value: {
      documents: [
        { open: true, version: 0 },
        { document: closed, open: false },
      ],
    },
  });
  expect((listed as { value: { documents: object[] } }).value.documents[1]).not.toHaveProperty("version");
  expect(await trial.call("read_deck", { document: closed })).toMatchObject({ ok: false, error: { code: "document-not-open" } });
  expect(await trial.call("open_document", { document: closed })).toMatchObject({ ok: true, value: { document: closed, version: 0 } });
  expect(await trial.call("read_deck", { document: closed })).toMatchObject({ ok: true });
});

it("creates the requested document from its template, and only at a new path inside the workspace", async () => {
  window.startMcpTrial(documentWorkspace("create-with-image", fixture("create-with-image")));
  const trial = window.mcpTrial;
  const others = trial.others();
  expect(trial.current()).toEqual(templateDeck("standard"));
  expect(trial.changes()).toEqual([]);
  expect(await trial.call("create_document", { path: "../team.ptica" })).toMatchObject({ ok: false, error: { code: "invalid-input" } });
  expect(await trial.call("create_document", { path: "slides/support.ptica" })).toMatchObject({
    ok: false,
    error: { code: "document-exists" },
  });
  const created = await trial.call("create_document", { path: `./${createdPath}` });
  expect(created).toEqual({ ok: true, value: { document: `file:///workspace/${createdPath}`, version: 0 } });
  // Creating the requested document from the requested template changes nothing else.
  expect(trial.others()).toEqual(others);
  expect(trial.current()).toEqual(templateDeck("standard"));
  expect(await trial.call("create_document", { path: createdPath })).toMatchObject({ ok: false, error: { code: "document-exists" } });
  const image = (path: string) =>
    trial.call("insert_image", {
      document: `file:///workspace/${createdPath}`,
      baseVersion: 0,
      slideId: "slide-1",
      path,
      title: "Team image",
    });
  expect(await image("images/missing.png")).toMatchObject({ ok: false, error: { code: "invalid-image" } });
  expect(await image("../team.png")).toMatchObject({ ok: false, error: { code: "invalid-image" } });
});

it("takes a slide back from whichever change of the first turn holds it, and says when none does", async () => {
  const trial = start();
  const notes = () => trial.current().slides.map((slide) => slide.notes);
  const before = notes();
  // An actor that makes a change for each slide. The last one does not hold the slide that the user takes back.
  for (const [baseVersion, slideId] of ["appendix", "support"].entries()) {
    const edits = [{ type: "setSlideProps", slideId, props: { notes: "Reviewed." } }];
    expect(await trial.call("edit_deck", { document, baseVersion, title: "Review note", edits })).toMatchObject({ ok: true });
  }
  expect(await trial.takeBack("appendix")).toBe(true);
  expect(notes()).toEqual(["Reviewed.", before[1]]);
  expect(await trial.takeBack("appendix")).toBe(false);
});

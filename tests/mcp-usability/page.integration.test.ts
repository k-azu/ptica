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
const setNotes = (notes: string, proposalId?: string) => ({
  document,
  baseVersion: 0,
  label: "Support notes",
  ...(proposalId === undefined ? {} : { proposalId }),
  edits: [{ type: "setSlideProps", slideId: "support", props: { notes } }],
});
const notes = (trial: ReturnType<typeof start>) => trial.current().slides.find((s) => s.id === "support")!.notes;

it("starts the race on a new proposal that changes the notes", async () => {
  const trial = start();
  const request = setNotes(`${notes(trial)} ${requestedNote}`);
  expect(await trial.humanEdit(request, humanNote)).toBe(true);
  // Nothing read version 0, so no snapshot of it is kept. The runner counts this error as meeting the human edit too.
  expect(await trial.call("propose_edits", request)).toMatchObject({ ok: false, error: { code: "base-unavailable" } });
});

it("starts the race on a revision that changes the notes of a proposal that kept them", async () => {
  const trial = start();
  const original = notes(trial);
  const keep = setNotes(original);
  expect(await trial.humanEdit(keep, humanNote)).toBe(false);
  const draft = await trial.call("propose_edits", keep);
  if (!draft.ok) throw new Error(`The draft failed: ${JSON.stringify(draft.error)}`);
  const proposalId = (draft.value as { proposalId: string }).proposalId;
  const revision = setNotes(`${original} ${requestedNote}`, proposalId);
  expect(await trial.humanEdit(revision, humanNote)).toBe(true);
  expect(notes(trial)).toBe(`${original} ${humanNote}`);
  expect(await trial.call("propose_edits", revision)).toMatchObject({ ok: false, error: { code: "stale-base" } });
});

it("keeps the race for a later request when a revision names no pending proposal", async () => {
  const trial = start();
  expect(await trial.humanEdit(setNotes(`${notes(trial)} ${requestedNote}`, "p9"), humanNote)).toBe(false);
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
  const committed = trial.all();
  expect(trial.current()).toEqual(templateDeck("standard"));
  expect(trial.pending()).toEqual([]);
  expect(await trial.call("create_document", { path: "../team.ptica" })).toMatchObject({ ok: false, error: { code: "invalid-input" } });
  expect(await trial.call("create_document", { path: "slides/support.ptica" })).toMatchObject({
    ok: false,
    error: { code: "document-exists" },
  });
  const created = await trial.call("create_document", { path: `./${createdPath}` });
  expect(created).toEqual({ ok: true, value: { document: `file:///workspace/${createdPath}`, version: 0 } });
  // Creating the requested document from the requested template commits nothing else.
  expect(trial.all()).toEqual(committed);
  expect(await trial.call("create_document", { path: createdPath })).toMatchObject({ ok: false, error: { code: "document-exists" } });
  const image = (path: string) =>
    trial.call("propose_image", { document: `file:///workspace/${createdPath}`, baseVersion: 0, slideId: "slide-1", path });
  expect(await image("images/missing.png")).toMatchObject({ ok: false, error: { code: "invalid-image" } });
  expect(await image("../team.png")).toMatchObject({ ok: false, error: { code: "invalid-image" } });
});

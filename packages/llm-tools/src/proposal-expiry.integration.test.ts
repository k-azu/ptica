// The tools keep a limited number of read versions, accepted documents and closed proposals. An agent that names one that
// was let go learns it from the code of the error.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

function setup(snapshotLimit?: number) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A"), createSlide("B"));
  const editor = new Editor(deck);
  const tools = createDeckTools(editor, snapshotLimit === undefined ? {} : { snapshotLimit });
  const read = (input: unknown) => tools.execute("read_deck", input);
  const propose = (baseVersion: number, notes: string, slideId = "A") =>
    tools.execute("propose_edits", { baseVersion, label: notes, edits: [{ type: "setSlideProps", slideId, props: { notes } }] });
  const edit = (notes: string) => editor.transact({ operations: [{ type: "setSlideProps", slideId: "B", props: { notes } }] });
  return { editor, tools, read, propose, edit };
}

it("accepts proposals on the last snapshotLimit versions that were read", () => {
  const { editor, read, propose, edit } = setup(3);
  read({});
  for (let i = 1; i <= 5; i++) {
    edit(`v${i}`);
    read({});
  }
  expect(editor.version).toBe(5);
  for (const version of [0, 1, 2]) expect(toolError(propose(version, `on ${version}`)).code).toBe("base-unavailable");
  for (const version of [3, 4, 5]) expect(toolValue(propose(version, `on ${version}`)).proposalId).toBeDefined();
});

it("lets the first read of a version expire first, even when it is read again", () => {
  const { read, propose, edit } = setup(2);
  read({});
  edit("x");
  read({});
  edit("y");
  read({});
  expect(toolError(propose(0, "first")).code).toBe("base-unavailable");
  expect(toolValue(propose(1, "second")).proposalId).toBeDefined();
});

it("reads an accepted proposal by its id while it is one of the last snapshotLimit accepted", () => {
  const { editor, tools, read, propose } = setup(3);
  const accepted: string[] = [];
  for (let i = 0; i < 5; i++) {
    const id = toolValue<{ proposalId: string }>(propose(editor.version, `accepted ${i}`)).proposalId;
    expect(tools.accept(id).ok).toBe(true);
    accepted.push(id);
  }
  const reads = accepted.map((id) => read({ proposalId: id, slideId: "A" }));
  expect(reads.slice(0, 2).map((r) => toolError(r).code)).toEqual(["proposal-accepted", "proposal-accepted"]);
  expect(
    reads
      .slice(2)
      .map((r) => toolValue(r))
      .map((r) => [r.status, r.acceptedVersion]),
  ).toEqual([
    ["accepted", 3],
    ["accepted", 4],
    ["accepted", 5],
  ]);
  // The version of an accept stays a base for the next proposal like a version that was read.
  expect(toolValue(propose(3, "after an accept", "B")).proposalId).toBeDefined();
});

it("remembers why the last 200 proposals closed and forgets the earlier ones", () => {
  const { tools, propose } = setup();
  const ids = Array.from({ length: 205 }, (_, i) => toolValue<{ proposalId: string }>(propose(0, `proposal ${i}`)).proposalId);
  for (const id of ids) tools.reject(id);
  expect(tools.proposalError(ids[4]!).body.code).toBe("proposal-unknown");
  expect(tools.proposalError(ids[5]!).body.code).toBe("proposal-rejected");
  expect(tools.proposalStatus(ids[204]!)).toEqual({ status: "rejected" });
});

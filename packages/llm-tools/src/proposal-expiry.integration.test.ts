// The tools keep a limited number of read versions, accepted documents and closed proposals. An agent that names one that
// was let go learns it from the code of the error.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createDeckTools } from "./index.ts";

function setup(snapshotLimit?: number) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("A"), createSlide("B"));
  const editor = new Editor(deck);
  const tools = createDeckTools(editor, snapshotLimit === undefined ? {} : { snapshotLimit });
  const call = (name: string, input: unknown) => JSON.parse(tools.execute(name, input).content);
  const propose = (baseVersion: number, notes: string, slideId = "A") =>
    call("propose_edits", { baseVersion, label: notes, edits: [{ type: "setSlideProps", slideId, props: { notes } }] });
  const edit = (notes: string) => editor.transact({ operations: [{ type: "setSlideProps", slideId: "B", props: { notes } }] });
  return { editor, tools, call, propose, edit };
}

it("accepts proposals on the last snapshotLimit versions that were read", () => {
  const { editor, call, propose, edit } = setup(3);
  call("read_deck", {});
  for (let i = 1; i <= 5; i++) {
    edit(`v${i}`);
    call("read_deck", {});
  }
  expect(editor.version).toBe(5);
  for (const version of [0, 1, 2]) expect(propose(version, `on ${version}`).code).toBe("base-unavailable");
  for (const version of [3, 4, 5]) expect(propose(version, `on ${version}`).proposalId).toBeDefined();
});

it("lets the first read of a version expire first, even when it is read again", () => {
  const { call, propose, edit } = setup(2);
  call("read_deck", {});
  edit("x");
  call("read_deck", {});
  edit("y");
  call("read_deck", {});
  expect(propose(0, "first").code).toBe("base-unavailable");
  expect(propose(1, "second").proposalId).toBeDefined();
});

it("reads an accepted proposal by its id while it is one of the last snapshotLimit accepted", () => {
  const { editor, tools, call, propose } = setup(3);
  const accepted: string[] = [];
  for (let i = 0; i < 5; i++) {
    const id = propose(editor.version, `accepted ${i}`).proposalId as string;
    expect(tools.accept(id).ok).toBe(true);
    accepted.push(id);
  }
  const read = accepted.map((id) => call("read_deck", { proposalId: id, slideId: "A" }));
  expect(read.slice(0, 2).map((r) => r.code)).toEqual(["proposal-accepted", "proposal-accepted"]);
  expect(read.slice(2).map((r) => [r.status, r.acceptedVersion])).toEqual([
    ["accepted", 3],
    ["accepted", 4],
    ["accepted", 5],
  ]);
  // The version of an accept stays a base for the next proposal like a version that was read.
  expect(propose(3, "after an accept", "B").proposalId).toBeDefined();
});

it("remembers why the last 200 proposals closed and forgets the earlier ones", () => {
  const { tools, propose } = setup();
  const ids = Array.from({ length: 205 }, (_, i) => propose(0, `proposal ${i}`).proposalId as string);
  for (const id of ids) tools.reject(id);
  expect(tools.proposalError(ids[4]!).body.code).toBe("proposal-unknown");
  expect(tools.proposalError(ids[5]!).body.code).toBe("proposal-rejected");
  expect(tools.proposalStatus(ids[204]!)).toEqual({ status: "rejected" });
});

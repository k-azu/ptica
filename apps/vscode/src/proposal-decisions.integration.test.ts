// The accepts and discards of the view, sent to a real document session the way the extension host sends them.
import { createEmptyDeck, createSlide, type Deck, type ImageAsset } from "@ptica/extension-office/model";
import { DocumentSession } from "@ptica/host-tools";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { documentSdk } from "./extensions.ts";
import {
  acceptProposal,
  acceptWithImages,
  type Decision,
  type DecisionDocument,
  decide,
  decisionOutcome,
  ProposalDecisions,
  rejectProposal,
  rejectProposals,
} from "./proposal-decisions.ts";

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  let writes = 0;
  const session = new DocumentSession(documentSdk(), deck, async () => {
    writes++;
    // The next request arrives while the write takes its time.
    await new Promise((resolve) => setTimeout(resolve, 20));
    return true;
  });
  const propose = (id: string) =>
    toolValue(
      session.tools.execute("propose_edits", {
        baseVersion: session.editor.version,
        label: id,
        edits: [{ type: "addTextBox", slideId: "s", id, rect: { x: 0, y: 0, width: 100, height: 40 }, text: id }],
      }),
    ).proposalId as string;
  const decisions = new ProposalDecisions();
  // As the extension host does, decide from the state first, then run.
  const decide = (id: string, method: Decision) =>
    decisions.run(id, method, async () => {
      const outcome = decisionOutcome(session.tools.proposalStatus(id).status, method);
      if (outcome === "done") return true;
      if (outcome !== "proceed") throw new Error(outcome.message);
      if (method === "reject") session.tools.reject(id);
      else await session.accept(id);
      return true;
    });
  return { session, propose, decide, writes: () => writes };
}

it("applies overlapping accepts of one proposal once, and takes another accept of an applied proposal as done", async () => {
  const { session, propose, decide, writes } = setup();
  const id = propose("a");
  await expect(Promise.all([decide(id, "accept"), decide(id, "accept"), decide(id, "accept")])).resolves.toEqual([true, true, true]);
  expect(writes()).toBe(1);
  expect(session.editor.version).toBe(1);
  await expect(decide(id, "accept")).resolves.toBe(true);
  expect(writes()).toBe(1);
});

it("refuses other decisions during acceptance and leaves other documents editable", async () => {
  const { propose, decide, session } = setup();
  const id = propose("a");
  const other = propose("b");
  const accepted = decide(id, "accept");
  await expect(decide(id, "reject")).rejects.toThrow("being applied");
  await expect(decide(other, "accept")).rejects.toThrow("being applied");
  await expect(decide(other, "reject")).rejects.toThrow("being applied");
  expect(() => new ProposalDecisions().assertEditable()).not.toThrow();
  await accepted;
  expect(session.tools.proposalStatus(id).status).toBe("accepted");
  await expect(decide(other, "reject")).resolves.toBe(true);
});

it("unlocks after a failed accept without executing a discard requested during the write", async () => {
  const events: (string | null)[] = [];
  const decisions = new ProposalDecisions((id) => events.push(id));
  const accepted = decisions.run("p", "accept", async () => {
    throw new Error("Write failed");
  });
  expect(() => decisions.assertEditable()).toThrow("being applied");
  const discarded = decisions.run("p", "reject", async () => events.push("discard"));
  await expect(discarded).rejects.toThrow("being applied");
  await expect(accepted).rejects.toThrow("Write failed");
  expect(events).toEqual(["p", null]);
  expect(() => decisions.assertEditable()).not.toThrow();
});

it("gives the reason for an accept that cannot run, and takes a discard of a discarded or broken proposal as done", async () => {
  const { propose, decide, session } = setup();
  const rejected = propose("a");
  await decide(rejected, "reject");
  await expect(decide(rejected, "reject")).resolves.toBe(true);
  await expect(decide(rejected, "accept")).rejects.toThrow("Proposal discarded");
  await expect(decide("p404", "accept")).rejects.toThrow("Proposal not found");
  expect(decisionOutcome("needs-rebuild", "accept")).toEqual({ message: expect.stringContaining("no longer applies") });
  expect(decisionOutcome("needs-rebuild", "reject")).toBe("proceed");
  expect(decisionOutcome("replaced", "accept")).toEqual({ message: expect.stringContaining("replaced this proposal") });
  // A proposal that closed without applying is already where a discard would leave it.
  for (const status of ["base-rejected", "withdrawn", "base-withdrawn"] as const) expect(decisionOutcome(status, "reject")).toBe("done");
  expect(decisionOutcome("accepted", "reject")).toEqual({ message: expect.stringContaining("already applied") });
  expect(session.editor.version).toBe(0);
});

it("adds the images of an accepted proposal in a new object, since the versions of the document share theirs", async () => {
  const kept = new Uint8Array([1]);
  const earlier: Record<string, Uint8Array> = Object.assign(Object.create(null), { kept });
  const model = { images: earlier };
  // A proposal that uses an image of the document again, whose accept fails, leaves the image in the version.
  const failed = acceptWithImages(model, { kept, added: new Uint8Array([2]) }, async () => {
    throw new Error("conflict");
  });
  await expect(failed).rejects.toThrow("conflict");
  expect(model.images).toBe(earlier);
  expect(Object.keys(earlier)).toEqual(["kept"]);
  await acceptWithImages(model, { added: new Uint8Array([2]) }, async () => {});
  expect(Object.keys(model.images).sort()).toEqual(["added", "kept"]);
  expect(Object.keys(earlier)).toEqual(["kept"]);
});

/** An open document as the person's decisions see it, with what they did to the views. */
function openDocument(options: { interfere?: () => void } = {}) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  /** What the host wrote last, which a reload takes in again as VS Code's document. */
  let written: Deck | undefined;
  const model: DecisionDocument = {
    images: Object.create(null),
    stagedImages: Object.create(null),
    decisions: new ProposalDecisions(),
    measure: async () => [],
    session: new DocumentSession(
      documentSdk(),
      deck,
      async (next) => {
        written = next;
        options.interfere?.();
        return true;
      },
      { acceptAsset: (asset) => Boolean(model.stagedImages[asset.id]) && asset.uri === `asset:${asset.id}` },
    ),
  };
  const effects = {
    released: [] as string[],
    broadcasts: 0,
    reload: () => {
      if (written) model.session.ingest(written);
    },
    release: (id: string) => {
      effects.released.push(id);
      delete model.stagedImages[id];
    },
    broadcast: () => {
      effects.broadcasts++;
    },
  };
  const propose = (input: Record<string, unknown>) =>
    toolValue(model.session.tools.execute("propose_edits", { baseVersion: model.session.editor.version, ...input })).proposalId as string;
  const accept = (args: Parameters<typeof acceptProposal>[1]) =>
    decide(model, args.id, "accept", () => acceptProposal(model, args, effects));
  return { model, effects, propose, accept };
}
const notes = (slideId: string, text: string) => ({ type: "setSlideProps", slideId, props: { notes: text } });

it("keeps the staged images of every alternative of a pending proposal when another proposal is decided", async () => {
  const { model, effects, propose, accept } = openDocument();
  const image: ImageAsset = { kind: "image", id: "img-b", uri: "asset:img-b", mimeType: "image/png", pixelWidth: 10, pixelHeight: 10 };
  model.stagedImages["img-b"] = new Uint8Array([1, 2, 3]);
  const pick = propose({
    label: "pick",
    variants: [
      { label: "A", edits: [notes("s1", "a")] },
      { label: "B", edits: [{ type: "insertAsset", index: 0, asset: image }] },
    ],
  });
  const other = propose({ label: "other", edits: [notes("s2", "other")] });
  await expect(decide(model, other, "reject", () => rejectProposal(model, other, undefined, effects))).resolves.toEqual({ ok: true });
  expect(effects.released).toEqual([]);
  // The second alternative still applies with its image.
  await expect(accept({ id: pick, variant: 1 })).resolves.toEqual({ ok: true });
  expect(model.session.editor.deck.assets.map((asset) => asset.id)).toContain("img-b");
  expect(model.images["img-b"]).toEqual(new Uint8Array([1, 2, 3]));
});

it("refuses the accept of a proposal that a revision replaced as revised, and applies nothing", async () => {
  const { model, effects, propose, accept } = openDocument();
  const first = propose({ label: "notes", edits: [notes("s1", "first")] });
  const version = model.session.editor.version;
  const revision = propose({ label: "notes", proposalId: first, edits: [notes("s1", "second")] });
  await expect(accept({ id: first, reviewedVersion: version })).resolves.toEqual({ ok: false, revised: true, message: expect.any(String) });
  expect(model.session.editor.version).toBe(version);
  expect(model.session.editor.deck.slides[0]!.notes ?? "").toBe("");
  expect(model.session.tools.proposalStatus(revision).status).toBe("pending");
  expect(effects.broadcasts).toBe(0);
});

it("refuses the accept of a version the person did not review as changed", async () => {
  const { model, propose, accept } = openDocument();
  const id = propose({ label: "notes", edits: [notes("s1", "proposal")] });
  const reviewed = model.session.editor.version;
  await model.session.apply([{ type: "setSlideProps", slideId: "s2", props: { notes: "person" } }], reviewed);
  await expect(accept({ id, reviewedVersion: reviewed })).resolves.toEqual({ ok: false, changed: true, message: expect.any(String) });
  expect(model.session.tools.proposalStatus(id).status).toBe("pending");
});

it("reports a partial accept as applied when the reload after resync-required records it", async () => {
  let interfere = true;
  const { model, effects, propose, accept } = openDocument({
    // Another change arrives while the host writes, so the Editor cannot commit what the host wrote.
    interfere: () => {
      if (!interfere) return;
      interfere = false;
      model.session.editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "elsewhere" } }] });
    },
  });
  model.stagedImages.orphan = new Uint8Array([9]);
  const id = propose({ label: "notes", edits: [notes("s1", "one"), notes("s2", "two")] });
  await expect(accept({ id, units: ["slide:s1"] })).resolves.toEqual({ ok: true });
  expect(model.session.tools.proposalStatus(id).status).toBe("partially-accepted");
  expect(model.session.editor.deck.slides.map((slide) => slide.notes ?? "")).toEqual(["one", ""]);
  expect(effects.released).toEqual(["orphan"]);
  expect(effects.broadcasts).toBe(1);
});

it("sends a whole chain back as one decision, though its continuation closes with its base before the host reaches it", async () => {
  const { model, effects, propose } = openDocument();
  const base = propose({ label: "base", edits: [notes("s1", "base")] });
  const next = propose({ label: "next", after: base, edits: [notes("s2", "next")] });
  await expect(rejectProposals(model, [base, next], "not now", effects)).resolves.toEqual({ ok: true });
  expect(model.session.tools.proposalStatus(base)).toMatchObject({ status: "rejected", comment: "not now" });
  expect(model.session.tools.proposalStatus(next)).toMatchObject({ status: "base-rejected", base });
});

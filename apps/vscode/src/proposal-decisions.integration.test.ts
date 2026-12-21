// 画面の反映・破棄を、実際の文書セッションへ重ねて依頼する。拡張ホストは同じ部品で依頼をまとめる。
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { DocumentSession } from "@ptica/host-tools";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { documentSdk } from "./extensions.ts";
import { acceptWithImages, type Decision, decisionOutcome, ProposalDecisions } from "./proposal-decisions.ts";

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  let writes = 0;
  const session = new DocumentSession(documentSdk(), deck, async () => {
    writes++;
    // 書き込みに時間がかかる間に、次の依頼が届く状況を作る。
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
  // 拡張ホストと同じく、状態から結果を決めてから実行する。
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

it("同じ提案への反映が重なっても1回だけ反映し、反映済みの提案の再度の反映は誤りにしない", async () => {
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

it("使えない提案の反映は理由を利用者向けに返し、破棄済み・載せ直しが要る提案の破棄は誤りにしない", async () => {
  const { propose, decide, session } = setup();
  const rejected = propose("a");
  await decide(rejected, "reject");
  await expect(decide(rejected, "reject")).resolves.toBe(true);
  await expect(decide(rejected, "accept")).rejects.toThrow("Proposal discarded");
  await expect(decide("p404", "accept")).rejects.toThrow("Proposal not found");
  expect(decisionOutcome("needs-rebuild", "accept")).toEqual({ message: expect.stringContaining("no longer applies") });
  expect(decisionOutcome("needs-rebuild", "reject")).toBe("proceed");
  expect(decisionOutcome("replaced", "accept")).toEqual({ message: expect.stringContaining("replaced this proposal") });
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

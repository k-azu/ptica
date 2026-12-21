import assert from "node:assert/strict";
import type { Frame } from "playwright";
import { reviewPane } from "./review.ts";
import type { ScenarioDocument } from "./scenario-document.ts";

type Tool = (name: string, args?: Record<string, unknown>) => Promise<{ version: number; proposalId?: string }>;

/**
 * A proposal from the agent waits in the list while a modal dialog of the view, such as the master editor, is open. The
 * review hides the editor, which holds the dialog, and the hidden dialog would keep the review inert.
 */
export async function checkProposalDuringDialog(frame: Frame, doc: ScenarioDocument, tool: Tool): Promise<void> {
  await frame.getByRole("banner").getByLabel("メインメニュー").click();
  await frame.getByRole("button", { name: "マスター編集", exact: true }).click();
  const editor = frame.getByRole("dialog", { name: "マスター編集", exact: true });
  await editor.waitFor();
  // Without the dialog, the canvas counts as idle while the focus is on a button.
  const finish = editor.getByRole("button", { name: "変更を保存して終了", exact: true });
  await finish.focus();
  const label = "ダイアログの間に届く提案";
  const { proposalId } = await tool("propose_edits", {
    baseVersion: (await tool("read_deck")).version,
    label,
    edits: [
      {
        type: "addTextBox",
        slideId: doc.deck.slides[0]!.id,
        id: "dialog-proposal",
        rect: { x: 28.35, y: 28.35, width: 200, height: 40 },
        text: "AIの提案",
      },
    ],
  });
  assert.ok(proposalId);
  // The view either opens the review or lists the proposal.
  await frame.waitForFunction(
    (label) =>
      document.querySelector<HTMLElement>(".pg-review-pane")?.hidden === false ||
      [...document.querySelectorAll(".pg-ai-proposals li")].some((li) => li.textContent?.includes(label)),
    label,
  );
  assert.equal(await reviewPane(frame).isVisible(), false, "the review does not open behind the dialog");
  const item = frame.locator(".pg-ai-proposals li[data-new]").filter({ hasText: label });
  assert.equal(await item.count(), 1, "the list marks the proposal new");
  assert.ok(await editor.isVisible(), "the dialog stays");
  await finish.click();
  await editor.waitFor({ state: "hidden" });
  // The person reviews it after the dialog, from the list. The panels return to how they were.
  const aiTab = frame.getByRole("tab", { name: "AI", exact: true });
  const collapsed = !(await aiTab.isVisible());
  if (collapsed) await frame.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
  const shownTab = await frame.locator('.pg-inspector [role="tab"][aria-selected="true"]').first().textContent();
  await aiTab.click();
  // Open the dialog in the same task as the request, before the extension can send the review back.
  const before = await item.elementHandle();
  await item.getByRole("button", { name: "確認", exact: true }).evaluate((button) => {
    (button as HTMLButtonElement).click();
    [...document.querySelectorAll("button")].find((b) => b.textContent === "マスター編集")!.click();
  });
  await editor.waitFor();
  // The request clears the new marker internally. Its reply renders the item again as new.
  await frame.waitForFunction(
    (before) => !before.isConnected || document.querySelector<HTMLElement>(".pg-review-pane")?.hidden === false,
    before,
  );
  assert.equal(await reviewPane(frame).isVisible(), false);
  await finish.click();
  await editor.waitFor({ state: "hidden" });
  await checkReviewThatWaitedForTheDocument(frame, doc, tool, proposalId);
  // The proposal that waited is the one in review now, so sending it back empties the list.
  const review = reviewPane(frame);
  await review.waitFor({ state: "visible" });
  await frame.getByRole("button", { name: "差し戻す", exact: true }).click();
  await review.waitFor({ state: "hidden" });
  await frame.locator(".pg-ai-proposals").waitFor({ state: "detached" });
  if (shownTab) await frame.getByRole("tab", { name: shownTab, exact: true }).click();
  if (collapsed) await frame.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
  console.log("VS Code: a proposal that arrives while the master editor is open waits in the list");
}

/**
 * A proposal on a version that the view does not have yet opens once the view has it. When a dialog is open by then, the
 * proposal goes to the list and no longer counts as the one in review, so the next proposal opens on its own.
 */
async function checkReviewThatWaitedForTheDocument(frame: Frame, doc: ScenarioDocument, tool: Tool, waiting: string): Promise<void> {
  // A dialog that just closed keeps its own copy of the header in the page for a moment, so the menu of the editor is
  // the one in the banner.
  // The order of these messages depends on timing in the extension. Send the first ones from here.
  const answers = await frame.evaluateHandle((id) => {
    const received: string[] = [];
    window.addEventListener("message", (event) => {
      if (event.data.kind === "proposal" && event.data.version >= 0) received.push(event.data.id);
    });
    (document.activeElement as HTMLElement | null)?.blur();
    // A proposal on a version the view does not have yet: the host sends the review data with it, but the view keeps
    // the ID and asks again once it has the document.
    const data = { kind: "proposal", id, label: "", version: -1, review: null, images: {} };
    window.dispatchEvent(new MessageEvent("message", { data }));
    return received;
  }, waiting);
  await frame.getByRole("banner").getByLabel("メインメニュー").click();
  await frame.getByRole("button", { name: "マスター編集", exact: true }).click();
  const editor = frame.getByRole("dialog", { name: "マスター編集", exact: true });
  await editor.waitFor();
  // A patch on an unknown version makes the view read the whole document again, and then the proposal.
  await frame.evaluate(() => {
    const patch = { baseVersion: -1, version: Number.MAX_SAFE_INTEGER, operations: [], images: {} };
    window.dispatchEvent(new MessageEvent("message", { data: { kind: "patch", patch } }));
  });
  await frame.waitForFunction(({ answers, waiting }) => answers.includes(waiting), { answers, waiting });
  assert.equal(await reviewPane(frame).isVisible(), false, "the review does not open behind the dialog");
  // The master editor does not save over a document that was read again.
  await editor.getByRole("button", { name: "変更を破棄して終了", exact: true }).click();
  await editor.waitFor({ state: "hidden" });
  const { proposalId } = await tool("propose_edits", {
    baseVersion: (await tool("read_deck")).version,
    label: "次に届く提案",
    edits: [{ type: "setSlideProps", slideId: doc.deck.slides[0]!.id, props: { notes: "次の提案" } }],
  });
  assert.ok(proposalId);
  await frame.waitForFunction(({ answers, proposalId }) => answers.includes(proposalId), { answers, proposalId });
  const review = reviewPane(frame);
  await review.waitFor({ state: "visible" });
  assert.equal(await frame.locator("#app").getAttribute("data-review"), proposalId, "the next proposal opens on its own");
  await frame.getByRole("button", { name: "差し戻す", exact: true }).click();
  // A decision opens the proposal that was waiting for it, without the person asking for it again (L10).
  await frame.locator(`#app[data-review="${waiting}"]`).waitFor();
  await answers.dispose();
}

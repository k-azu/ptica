import assert from "node:assert/strict";
import type { Frame } from "playwright";
import type { ScenarioDocument } from "./scenario-document.ts";

type Tool = (name: string, args?: Record<string, unknown>) => Promise<{ version: number; proposalId?: string }>;

/**
 * A proposal from the agent waits in the list while a modal dialog of the view, such as the master editor, is open. The
 * review hides the editor, which holds the dialog, and the hidden dialog would keep the review inert.
 */
export async function checkProposalDuringDialog(frame: Frame, doc: ScenarioDocument, tool: Tool): Promise<void> {
  await frame.locator('summary[aria-label="メインメニュー"]').click();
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
      document.getElementById("proposal") ||
      [...document.querySelectorAll(".pg-ai-proposals li")].some((li) => li.textContent?.includes(label)),
    label,
  );
  assert.equal(await frame.locator("#proposal").count(), 0, "the review does not open behind the dialog");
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
  await item.getByRole("button", { name: "確認", exact: true }).click();
  const review = frame.locator("#proposal");
  await review.waitFor();
  await review.getByRole("button", { name: "提案を破棄", exact: true }).click();
  await review.waitFor({ state: "detached" });
  if (shownTab) await frame.getByRole("tab", { name: shownTab, exact: true }).click();
  if (collapsed) await frame.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
  console.log("VS Code: a proposal that arrives while the master editor is open waits in the list");
}

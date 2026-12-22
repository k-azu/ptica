import assert from "node:assert/strict";
import { join } from "node:path";
import { createFrame, createParagraph, createSlide, createTextBody, createTextBox, createTextRun } from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { bridgeRequest } from "../src/bridge.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";
import { editorFrame, sleep, until } from "./wait.ts";

/** The review pane of the editor in the view. The editor keeps it hidden while no proposal is reviewed. */
export const reviewPane = (frame: Frame) => frame.locator(".pg-review-pane");

/** Whether the view has no review open and the editor takes input again. Pass it to waitForFunction. */
export const reviewClosed = (): boolean =>
  document.querySelector<HTMLElement>(".pg-review-pane")?.hidden !== false && !document.getElementById("app")!.inert;

/** The zoom of the focus view, which scales the slide and the rings around changed elements. */
async function focusZoom(frame: Frame): Promise<number> {
  return Number(
    await frame
      .locator(".pg-review-layer[data-active]")
      .evaluate((layer) => (layer as HTMLElement).style.getPropertyValue("--pg-review-zoom")),
  );
}

/** The elements a proposal changed or added, which the one-slide view rings. */
const MARKED = ".pg-review-layer[data-active] :is(.pg-review-changed, .pg-review-added)";

/** The ring around the first marked element of the visible side, as its style and its spread in CSS pixels. */
async function ring(frame: Frame): Promise<{ shown: boolean; spread: number }> {
  return frame
    .locator(MARKED)
    .first()
    .evaluate((node) => {
      const shadow = getComputedStyle(node).boxShadow;
      return { shown: shadow !== "none", spread: Number.parseFloat(shadow.split(" ").at(-1)!) };
    });
}

/** Whether the visible slide, or its changed elements with `changes`, lie whole in the focus view. */
function inView(frame: Frame, changes = false): Promise<boolean> {
  return frame.evaluate((changes) => {
    const view = document.querySelector(".pg-review-viewport")!.getBoundingClientRect();
    const targets = changes
      ? [...document.querySelectorAll(".pg-review-layer[data-active] :is(.pg-review-changed, .pg-review-added)")]
      : [document.querySelector(".pg-review-page")!];
    return targets.every((target) => {
      const rect = target.getBoundingClientRect();
      return (
        rect.left >= view.left - 0.5 && rect.top >= view.top - 0.5 && rect.right <= view.right + 0.5 && rect.bottom <= view.bottom + 0.5
      );
    });
  }, changes);
}

/**
 * Check that the review shows a changed slide large. The view zooms, switches sides in place, hides the rings around
 * changed elements, and keeps its state while a document update draws the proposal again. The review of `doc` must be
 * open on a proposal that adds an element to the first slide.
 */
export async function checkReviewFocus(frame: Frame, doc: ScenarioDocument): Promise<void> {
  const page = frame.page(),
    keyboard = page.keyboard;
  // The 変更後 of the first card, which the list draws next to the 変更前 of the same slide.
  const after = frame.locator(".pg-review-card").first().locator(".pg-review-open").nth(1);
  const width = () => after.locator(".pg-review-slide").evaluate((node) => node.getBoundingClientRect().width);
  /** Whether the 変更後 slide of the first card has grown well past the width it had, or has that width again. */
  const drawnWidth = ({ listWidth, grown }: { listWidth: number; grown: boolean }) => {
    const card = document.querySelector(".pg-review-card")!;
    const slide = card.querySelectorAll(".pg-review-open")[1]!.querySelector(".pg-review-slide")!;
    const width = slide.getBoundingClientRect().width;
    return grown ? width > listWidth + 100 : Math.abs(width - listWidth) < 1;
  };
  // The list scales its slides to the size of the view.
  const size = page.viewportSize()!;
  const listWidth = await width();
  await page.setViewportSize({ width: size.width + 600, height: size.height + 300 });
  await frame.waitForFunction(drawnWidth, { listWidth, grown: true });
  await page.setViewportSize(size);
  await frame.waitForFunction(drawnWidth, { listWidth, grown: false });

  await after.click();
  const view = frame.locator(".pg-review-viewport");
  await view.waitFor({ state: "visible" });
  assert.equal(await frame.locator(".pg-review-card").first().isVisible(), false, "The focus view replaces the list");
  const menu = frame.getByRole("combobox", { name: "表示倍率", exact: true });
  assert.equal(await menu.inputValue(), "fit");
  assert.ok(await inView(frame), "A fitted slide lies whole in the view");
  const fitted = await focusZoom(frame);
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-focus.png") });

  await keyboard.press("+");
  const larger = await focusZoom(frame);
  assert.ok(larger > fitted, `+ zooms in: ${fitted} -> ${larger}`);
  assert.equal(await menu.inputValue(), String(larger));
  let shown = await ring(frame);
  assert.ok(shown.shown && Math.abs(shown.spread * larger - 2) < 0.05, `The ring stays 2px wide on screen: ${shown.spread} at ${larger}`);

  await keyboard.press("h");
  assert.equal((await ring(frame)).shown, false, "H hides the rings");
  const toggle = frame.getByRole("switch", { name: "変更箇所を囲む", exact: true });
  assert.equal(await toggle.getAttribute("aria-checked"), "false");
  await toggle.click();
  assert.equal((await ring(frame)).shown, true, "The switch shows the rings again");
  assert.equal(await toggle.getAttribute("aria-checked"), "true");

  await frame.getByRole("button", { name: "変更箇所へズーム", exact: true }).click();
  const changes = await focusZoom(frame);
  assert.ok(changes > fitted, `Zooming to the changes enlarges them: ${changes}`);
  assert.ok(await inView(frame, true), "The changed elements lie whole in the view");
  shown = await ring(frame);
  assert.ok(Math.abs(shown.spread * changes - 2) < 0.05, `The ring stays 2px wide on screen: ${shown.spread} at ${changes}`);
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-changes.png") });

  // Space switches sides without moving the view.
  const scroll = () => view.evaluate((node) => [node.scrollLeft, node.scrollTop]);
  const position = await scroll();
  const sides = frame.getByRole("group", { name: "表示する版", exact: true });
  await view.focus();
  await keyboard.press("Space");
  assert.equal(await sides.getByRole("button", { name: "変更前", exact: true }).getAttribute("aria-pressed"), "true");
  assert.deepEqual(await scroll(), position);
  assert.equal(await focusZoom(frame), changes);
  await keyboard.press("Space");
  assert.equal(await sides.getByRole("button", { name: "変更後", exact: true }).getAttribute("aria-pressed"), "true");

  // A document update draws the proposal again in the same view. The update changes a setting of the whole document:
  // the host replaces a slide whose properties change, which would put the proposal for that slide in conflict.
  const original = doc.deck;
  const updated = doc.deck;
  updated.strictFirstAndLastChars = !(original.strictFirstAndLastChars ?? true);
  for (const deck of [updated, original]) {
    await view.evaluate((node) => {
      node.dataset.previous = "";
    });
    doc.replace(deck);
    // Until the host prepares the proposal for the new version, a redraw can show it in conflict with only its before
    // side. The view returns to the after side when the proposal is ready again.
    await frame
      .waitForFunction(
        () => {
          const shown = [...document.querySelectorAll<HTMLButtonElement>(".pg-review-sides button")].find(
            (b) => b.textContent === "変更後",
          );
          return document.querySelector(".pg-review-viewport:not([data-previous])") && shown?.getAttribute("aria-pressed") === "true";
        },
        undefined,
        { timeout: 10_000 },
      )
      .catch(async (error: unknown) =>
        assert.fail(
          `The redrawn review shows the after side again: ${await frame.locator(".pg-review-panel").textContent()} (${String(error)})`,
        ),
      );
    assert.equal(await focusZoom(frame), changes, "The redrawn view keeps the zoom");
    assert.deepEqual(await scroll(), position, "The redrawn view keeps the scroll position");
  }

  await keyboard.press("Escape");
  await view.waitFor({ state: "detached" });
  assert.ok(await after.isVisible(), "Escape returns to the list");
  assert.equal(
    await frame.evaluate(() => document.activeElement?.closest(".pg-review-card") === document.querySelector(".pg-review-card")),
    true,
    "The list focuses the card of the slide that was shown",
  );
  assert.ok(Math.abs((await width()) - listWidth) < 1);
}

/** What read_deck tells the test about the proposals of the document. */
interface DeckOverview {
  version: number;
  proposalId?: string;
  outcomes?: ({ id: string; label: string; status: string } & Record<string, unknown>)[];
}

/**
 * Check the review screen of the editor UI in the extension's webview: it opens when a proposal arrives, applies the
 * parts the person kept with their comment, chooses between alternatives, sends a proposal back, waits for later and
 * opens again from the list, swaps a revision in place, and says why an edited document no longer takes the proposal.
 */
export async function checkReview(root: vscode.Uri, browser: Browser): Promise<void> {
  const created = (await bridgeRequest(root.fsPath, "/call", {
    name: "create_document",
    arguments: { path: "slides/提案の確認.ptica" },
  })) as { document: string };
  const uri = vscode.Uri.parse(created.document);
  const call = async (name: string, args: Record<string, unknown> = {}) =>
    (await bridgeRequest(root.fsPath, "/call", { name, arguments: { document: created.document, ...args } })) as DeckOverview;
  const doc = new ScenarioDocument(await testApi(), uri);
  // Two slides, so that the person can apply the change to one of them and leave the other (D1).
  const start = doc.deck;
  start.slides.push(
    createSlide("slide-2", [
      createTextBox(
        "slide-2-text",
        createFrame(457200, 457200, 3000000, 600000),
        createTextBody([createParagraph([createTextRun("二枚目")])]),
      ),
    ]),
  );
  doc.replace(start);
  const frame = await editorFrame(browser, "提案の確認");
  const pane = frame.locator(".pg-review-pane");
  const panel = frame.locator(".pg-review-panel");
  const cards = frame.locator(".pg-review-card");
  const accept = frame.locator(".pg-review-accept");
  const comment = frame.getByRole("textbox", { name: "AI へのコメント（任意）", exact: true });
  const notes = (slideId: string, text: string) => ({ type: "setSlideProps", slideId, props: { notes: text } });
  const propose = async (input: Record<string, unknown>) => {
    const { version } = await call("read_deck");
    const result = await call("propose_edits", { baseVersion: version, ...input });
    assert.ok(result.proposalId);
    return result.proposalId;
  };
  const outcome = async () => (await call("read_deck")).outcomes?.[0];

  // A proposal that the person did not ask for opens the review while they are doing nothing else (L9).
  await propose({
    label: "ノートを書く",
    request: "両方のスライドに話す内容を",
    summary: "それぞれのスライドに話す内容を書きました。",
    edits: [notes("slide-1", "はじめに"), notes("slide-2", "まとめ")],
  });
  await pane.waitFor({ state: "visible" });
  assert.equal(await frame.locator(".pg-canvas-area").isVisible(), false, "The review takes the place of the canvas");
  assert.equal(await frame.getByRole("tab", { name: "デザイン", exact: true }).isDisabled(), true, "The editor is locked (U2)");
  assert.equal(await cards.count(), 2, "One card per slide the proposal changes");
  assert.match((await panel.textContent()) ?? "", /両方のスライドに話す内容を/);
  assert.match((await panel.textContent()) ?? "", /それぞれのスライドに話す内容を書きました。/);
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-list.png") });

  // The editing shortcuts stop at the review, so Ctrl+Z does not reach VS Code's undo while it is open (U3). The
  // comment keeps its own undo (D6).
  await comment.focus();
  await frame.page().keyboard.type("draft");
  await frame.page().keyboard.press("Control+z");
  await until(async () => (await comment.inputValue()) !== "draft", "Ctrl+Z undoes the typing in the comment");
  await accept.focus();
  await frame.page().keyboard.press("Control+z");
  await sleep(300);
  assert.equal(doc.deck.slides.length, 2, "The review keeps the undo shortcut from VS Code");
  assert.equal(await pane.isVisible(), true);

  // The person keeps the first slide only, and tells the agent why.
  await cards.nth(1).getByRole("checkbox").uncheck();
  assert.equal(await accept.textContent(), "選んだ 1 件を反映");
  await comment.fill("二枚目は今のままで");
  await accept.click();
  await pane.waitFor({ state: "hidden" });
  await until(() => doc.deck.slides[0]!.notes === "はじめに", "The note of the slide the person kept reaches the document");
  assert.ok(!doc.deck.slides[1]!.notes, "The slide the person unchecked stays as it was");
  const partial = await outcome();
  assert.equal(partial?.status, "partially-accepted");
  assert.deepEqual(partial?.acceptedUnits, ["slide:slide-1"]);
  assert.equal(partial?.comment, "二枚目は今のままで");
  await vscode.commands.executeCommand("undo");
  await until(() => !doc.deck.slides[0]!.notes, "The accept is one step of undo");

  // Alternatives: the person compares them and applies the one they picked (K1, D3).
  await propose({
    label: "まとめの言い方",
    variants: [
      { label: "短く", edits: [{ type: "setPlainText", elementId: "slide-2-text", text: "まとめ" }] },
      { label: "ていねいに", edits: [{ type: "setPlainText", elementId: "slide-2-text", text: "本日のまとめです" }] },
    ],
  });
  await pane.waitFor({ state: "visible" });
  assert.equal(await frame.locator(".pg-review-choice").count(), 2);
  assert.equal(await accept.textContent(), "短くを反映");
  await frame.locator(".pg-review-choice").nth(1).getByRole("radio").check();
  assert.equal(await accept.textContent(), "ていねいにを反映");
  await accept.click();
  await pane.waitFor({ state: "hidden" });
  await until(() => text(doc, "slide-2-text") === "本日のまとめです", "The alternative the person picked reaches the document");
  assert.equal((await outcome())?.variant, "ていねいに");
  await vscode.commands.executeCommand("undo");
  await until(() => text(doc, "slide-2-text") === "二枚目", "The applied alternative is one step of undo");

  // Sending a proposal back keeps the document and gives the agent the reason.
  await propose({ label: "色を変える", edits: [notes("slide-1", "色の案")] });
  await pane.waitFor({ state: "visible" });
  await comment.fill("色はこのままにしてください");
  await panel.getByRole("button", { name: "差し戻す", exact: true }).click();
  await pane.waitFor({ state: "hidden" });
  const sentBack = await outcome();
  assert.equal(sentBack?.status, "rejected");
  assert.equal(sentBack?.comment, "色はこのままにしてください");
  assert.ok(!doc.deck.slides[0]!.notes);

  // あとで確認 leaves the proposal in the list, and the list opens it again.
  const later = await propose({ label: "あとで見るノート", edits: [notes("slide-2", "あとで")] });
  await pane.waitFor({ state: "visible" });
  await panel.getByRole("button", { name: "あとで確認", exact: true }).click();
  await pane.waitFor({ state: "hidden" });
  // Closing the review gives the editor back the tab the person had open, so the list needs the AI tab again.
  await frame.getByRole("tab", { name: /^AI/ }).click();
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-proposal-list.png") });
  const item = frame.locator(".pg-proposal-card").filter({ hasText: "あとで見るノート" });
  // The card of a small proposal on one slide shows what it changes, so its review opens from 詳しく確認 (L7).
  await item.getByRole("button", { name: /^(詳しく確認|確認)$/ }).click();
  await pane.waitFor({ state: "visible" });

  // A proposal of another request waits for this review to end, and the review says how many wait (L10).
  await propose({ label: "別の依頼のノート", edits: [notes("slide-1", "別の依頼")] });
  await until(async () => ((await panel.textContent()) ?? "").includes("ほかに 1 件の提案"), "The review counts the proposals that wait");
  assert.equal(await pane.isVisible(), true, "A proposal of another request does not take over the review");

  // The agent revises the proposal under review: it swaps in place and keeps what the person wrote (R12).
  await comment.fill("書きかけのコメント");
  await call("propose_edits", {
    baseVersion: (await call("read_deck")).version,
    proposalId: later,
    label: "ノートを書き直す",
    edits: [notes("slide-2", "書き直したノート")],
  });
  await until(async () => ((await panel.textContent()) ?? "").includes("改訂"), "The review says that the agent revised the proposal");
  assert.match((await panel.textContent()) ?? "", /あとで見るノート/, "A revision adds to the proposal rather than renaming it");
  assert.equal(await comment.inputValue(), "書きかけのコメント");
  assert.match((await cards.first().textContent()) ?? "", /書き直したノート/);
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-revision.png") });

  // A change from outside the view, such as VS Code's undo from its menu, takes the slide away, so the proposal cannot
  // be applied. The review says so and stays open until the person closes it (U6, R9, B3).
  const without = doc.deck;
  without.slides = without.slides.filter((slide) => slide.id !== "slide-2");
  doc.replace(without);
  await until(
    async () => ((await panel.textContent()) ?? "").includes("今の文書には反映できません"),
    "The review says why it cannot be applied",
  );
  assert.equal(await accept.isDisabled(), true);
  await panel.getByRole("button", { name: "閉じる", exact: true }).click();
  await pane.waitFor({ state: "hidden" });
  doc.replace(start);
  await until(() => doc.deck.slides.length === 2, "The slide comes back");

  // The person's own edit in the view leaves the proposal behind: its card moves to 作り直しが必要 with the reason, and
  // 閉じる takes that card away and nothing else (L5). A revision does not rename the proposal.
  await frame.getByRole("tab", { name: /^AI/ }).click();
  await frame.locator(".pg-proposal-card:not(.pg-proposal-stale)").filter({ hasText: "あとで見るノート" }).waitFor();
  await frame.locator('.pg-thumb[data-slide-id="slide-2"]').click();
  await frame.getByRole("tab", { name: "ノート", exact: true }).click();
  await frame.getByLabel("発表者ノート本文").fill("人が書いたノート");
  await until(() => doc.deck.slides[1]!.notes === "人が書いたノート", "The person's note reaches the document");
  await frame.getByRole("tab", { name: /^AI/ }).click();
  const stale = frame.locator(".pg-proposal-stale").filter({ hasText: "あとで見るノート" });
  await stale.waitFor({ timeout: 5_000 });
  assert.match(
    (await stale.textContent()) ?? "",
    /あなたがスライド2を編集したため、今の文書には反映できません。理由は AI に伝わっています。/,
  );
  await frame.locator(".pg-proposal-history-toggle").click();
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-proposal-rebuild.png") });
  await stale.getByRole("button", { name: "閉じる", exact: true }).click();
  await stale.waitFor({ state: "detached" });
  // A waiting proposal can still be sent back from its card after the review closed, and the notice says so (T3).
  const row = frame.locator(".pg-proposal-card").filter({ hasText: "別の依頼のノート" });
  await row.getByRole("button", { name: "差し戻す", exact: true }).click();
  await frame.locator(".pg-notice").filter({ hasText: "「別の依頼のノート」を差し戻しました。" }).waitFor();

  // Two proposals of different requests change the same text, so the review compares them side by side (L4, K2).
  // Applying the second one ends the comparison and opens the proposal that waited, with one notice (F4, L10, T2).
  const short = await propose({
    label: "短くする",
    request: "短く",
    edits: [{ type: "setPlainText", elementId: "slide-2-text", text: "まとめ" }],
  });
  await pane.waitFor({ state: "visible" });
  await propose({
    label: "強調する",
    request: "強調",
    edits: [{ type: "setPlainText", elementId: "slide-2-text", text: "本日のまとめ！" }],
  });
  await until(async () => (await frame.locator(".pg-review-choice").count()) === 2, "The review compares the two proposals");
  const cover = await propose({ label: "表紙のノート", edits: [notes("slide-1", "表紙")] });
  await until(async () => ((await panel.textContent()) ?? "").includes("ほかに 1 件の提案"), "The comparison counts what waits");
  assert.equal(await reviewOf(frame), short);
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-comparison.png") });
  await frame.locator(".pg-review-choice").nth(1).getByRole("radio").check();
  await accept.click();
  await until(() => text(doc, "slide-2-text") === "本日のまとめ！", "The proposal the person picked reaches the document");
  await frame.locator(".pg-notice").filter({ hasText: "「強調する」を反映しました。「短くする」は作り直しが必要になりました。" }).waitFor();
  await until(async () => (await reviewOf(frame)) === cover, "The review moves on to the proposal that waited");
  assert.ok((await cards.count()) > 0, "The next review shows what its proposal changes");

  // The agent's revision is on its way when the person presses 反映: the view gets the host's messages after the press,
  // in their order. The accept names the version the person saw, so nothing is applied and the review says why (D10, B2).
  await holdMessages(frame);
  await call("propose_edits", {
    baseVersion: (await call("read_deck")).version,
    proposalId: cover,
    label: "表紙のノート",
    edits: [notes("slide-1", "改訂した表紙")],
  });
  await frame.waitForFunction(() => (window as unknown as { held: { kind: string }[] }).held.some((m) => m.kind === "proposal"));
  assert.equal(await reviewOf(frame), cover, "The view has not heard of the revision yet");
  await accept.click();
  await releaseAfterRevisedReply(frame);
  await panel
    .locator(".pg-review-banner")
    .filter({ hasText: "反映しませんでした。押したときに AI の改訂が届いていたためです。" })
    .waitFor();
  assert.ok(!doc.deck.slides[0]!.notes, "Nothing is applied");
  assert.notEqual(await reviewOf(frame), cover, "The review shows the revision in place of what the person saw");
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-stale.png") });
  await panel.getByRole("button", { name: "差し戻す", exact: true }).click();
  await pane.waitFor({ state: "hidden" });

  // With nothing left to decide, the AI tab shows the proposals section alone, with what was decided (SpecPanel B).
  await frame.getByRole("tab", { name: /^AI/ }).click();
  await frame.locator(".pg-proposal-stale").filter({ hasText: "短くする" }).getByRole("button", { name: "閉じる", exact: true }).click();
  await frame.locator(".pg-proposal-empty").filter({ hasText: "確認待ちの提案はありません。" }).waitFor();
  await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-proposal-empty.png") });
  assert.deepEqual(
    doc.deck.slides.map((slide) => slide.notes ?? ""),
    ["", "人が書いたノート"],
    "The document keeps the person's edit and none of the proposals they sent back",
  );
  console.log(
    "VS Code: the review applies the chosen parts, compares alternatives and proposals, waits, swaps a revision, blocks, refuses a replaced version and lists a proposal an edit left behind",
  );
}

/**
 * Hold back the host's messages to the view, as when they are still on their way, until `releaseAfterRevisedReply`.
 * The view's own listener hears each message first, so the hold hides the data of the host's messages from it.
 */
async function holdMessages(frame: Frame): Promise<void> {
  await frame.evaluate(() => {
    const view = window as unknown as { held: unknown[]; release: () => void };
    const original = Object.getOwnPropertyDescriptor(MessageEvent.prototype, "data")!;
    const kinds = new Set(["proposal", "proposals", "state", "accepting", "patch", "file_state", "reply"]);
    const taken = new WeakSet<Event>();
    view.held = [];
    Object.defineProperty(MessageEvent.prototype, "data", {
      configurable: true,
      get(this: MessageEvent) {
        const data = original.get!.call(this) as { kind?: string } | null;
        // The host's own requests, such as flush before each tool call, still get their replies.
        if (!kinds.has(data?.kind ?? "")) return data;
        if (!taken.has(this)) {
          taken.add(this);
          view.held.push(data);
        }
        return undefined;
      },
    });
    view.release = () => {
      Object.defineProperty(MessageEvent.prototype, "data", original);
      for (const data of view.held.splice(0)) window.dispatchEvent(new MessageEvent("message", { data }));
    };
  });
}

/** Wait until the host refused the accept as revised, then let the held messages reach the view in their order. */
async function releaseAfterRevisedReply(frame: Frame): Promise<void> {
  await frame.waitForFunction(() =>
    (window as unknown as { held: { kind: string; value?: { revised?: boolean } }[] }).held.some(
      (m) => m.kind === "reply" && m.value?.revised === true,
    ),
  );
  await frame.evaluate(() => (window as unknown as { release: () => void }).release());
}

/**
 * Check the decisions that end or move on a review as the playground makes them: a chain sent back from its card says
 * so once (T3), a revision of the side of a comparison the person chose, on its way while they pressed 反映, takes its
 * place and applies next (B2, R12), the base of a chain applied alone, with text that the view measures as the accept
 * writes it, leaves its continuation waiting and opens it next (L10), and a review the agent withdrew offers only 閉じる
 * (B3).
 */
export async function checkReviewDecisions(root: vscode.Uri, browser: Browser): Promise<void> {
  const created = (await bridgeRequest(root.fsPath, "/call", {
    name: "create_document",
    arguments: { path: "slides/提案の判断.ptica" },
  })) as { document: string };
  const call = async (name: string, args: Record<string, unknown> = {}) =>
    (await bridgeRequest(root.fsPath, "/call", { name, arguments: { document: created.document, ...args } })) as DeckOverview & {
      proposals?: { id: string; status: string }[];
    };
  const doc = new ScenarioDocument(await testApi(), vscode.Uri.parse(created.document));
  // A heading to compare two proposals on, and a box that grows to fit its text, which only the view can measure.
  const start = doc.deck;
  start.slides.push(
    createSlide("slide-2", [
      createTextBox("heading", createFrame(457200, 457200, 6000000, 600000), createTextBody([createParagraph([createTextRun("まとめ")])])),
      createTextBox(
        "fitted",
        createFrame(457200, 1371600, 3000000, 400000),
        createTextBody([createParagraph([createTextRun("説明")])], { autofit: { kind: "resizeShape" } }),
      ),
    ]),
  );
  doc.replace(start);
  const frame = await editorFrame(browser, "提案の判断");
  const page = frame.page();
  const pane = frame.locator(".pg-review-pane");
  const panel = frame.locator(".pg-review-panel");
  const accept = frame.locator(".pg-review-accept");
  const notice = frame.locator(".pg-notice");
  const notes = (slideId: string, text: string) => ({ type: "setSlideProps", slideId, props: { notes: text } });
  const setText = (elementId: string, text: string) => ({ type: "setPlainText", elementId, text });
  const propose = async (input: Record<string, unknown>) => {
    const result = await call("propose_edits", { baseVersion: (await call("read_deck")).version, ...input });
    assert.ok(result.proposalId);
    return result.proposalId;
  };
  const status = async (id: string) => {
    const { proposals = [], outcomes = [] } = await call("read_deck");
    return [...proposals, ...outcomes].find((entry) => entry.id === id)?.status;
  };

  // A chain sent back from its card goes back whole, and the notice says so once, as in the playground (T3).
  const base = await propose({ label: "ノートの土台", edits: [notes("slide-1", "土台")] });
  await pane.waitFor({ state: "visible" });
  const next = await propose({ label: "ノートの続き", after: base, edits: [notes("slide-2", "続き")] });
  await until(async () => ((await panel.textContent()) ?? "").includes("ほかに 1 件の提案"), "The continuation waits for the review");
  await panel.getByRole("button", { name: "あとで確認", exact: true }).click();
  await pane.waitFor({ state: "hidden" });
  await frame.getByRole("tab", { name: /^AI/ }).click();
  await frame
    .locator(".pg-proposal-group")
    .filter({ hasText: "ノートの続き" })
    .getByRole("button", { name: "差し戻す", exact: true })
    .click();
  await notice.filter({ hasText: "「ノートの土台」、「ノートの続き」を差し戻しました。" }).waitFor();
  assert.equal(await frame.locator(".pg-notice-error").count(), 0, "Sending the chain back is no failure");
  assert.equal(await status(base), "rejected");
  assert.equal(await status(next), "base-rejected");
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-chain-sent-back.png") });

  // The person picks the second of two proposals that change the heading, and presses 反映 while the agent's revision
  // of it is on its way. Nothing is applied; the review then shows the revision in the column they chose, and applies
  // it on the next press (B2, R12).
  await propose({ label: "短くする", request: "短く", edits: [setText("heading", "要点")] });
  await pane.waitFor({ state: "visible" });
  const strong = await propose({ label: "強調する", request: "強調", edits: [setText("heading", "本日のまとめ！")] });
  const choices = frame.locator(".pg-review-choice");
  await until(async () => (await choices.count()) === 2, "The review compares the two proposals");
  await choices.nth(1).getByRole("radio").check();
  await holdMessages(frame);
  const revision = await propose({
    label: "強調を強める",
    request: "強調",
    proposalId: strong,
    edits: [setText("heading", "本日のまとめ！！")],
  });
  await frame.waitForFunction(() => (window as unknown as { held: { kind: string }[] }).held.some((m) => m.kind === "proposal"));
  await accept.click();
  await releaseAfterRevisedReply(frame);
  await panel
    .locator(".pg-review-banner")
    .filter({ hasText: "反映しませんでした。押したときに AI の改訂が届いていたためです。" })
    .waitFor();
  await until(
    async () => ((await frame.locator(".pg-review-list").textContent()) ?? "").includes("本日のまとめ！！"),
    "The review shows the revision after the accept it stopped",
  );
  assert.equal(await choices.nth(1).getByRole("radio").isChecked(), true, "The choice follows the proposal to its revision");
  assert.equal(text(doc, "heading"), "まとめ", "Nothing is applied");
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-comparison-revised.png") });
  await accept.click();
  await until(() => text(doc, "heading") === "本日のまとめ！！", "The next press applies the revision");
  assert.equal(await status(revision), "accepted");
  await pane.waitFor({ state: "hidden" });

  // The base of a chain is applied alone. The view measures the box that grows with its text as the accept writes it,
  // and the continuation, which changes the same box again, still applies and opens next (X-2, L10).
  const height = () => doc.deck.slides[1]!.elements.find((element) => element.id === "fitted")!.frame.cy;
  const before = height();
  const longer = "説明を三行に分けて書きました。一行目の説明です。二行目の説明です。三行目の説明です。";
  const explain = await propose({ label: "説明を書く", edits: [setText("fitted", longer)] });
  await pane.waitFor({ state: "visible" });
  const extend = await propose({ label: "説明を足す", after: explain, edits: [setText("fitted", `${longer}四行目を足しました。`)] });
  await until(async () => ((await panel.textContent()) ?? "").includes("ほかに 1 件の提案"), "The continuation waits for its base");
  assert.equal(await reviewOf(frame), explain);
  await accept.click();
  await until(() => text(doc, "fitted") === longer, "The base reaches the document");
  assert.ok(height() > before, `The accept writes the measured height: ${before} -> ${height()}`);
  await until(async () => (await reviewOf(frame)) === extend, "The review moves on to the continuation");
  await notice.filter({ hasText: "「説明を書く」を反映しました。" }).waitFor();
  assert.equal(await status(extend), "pending", "The measured accept of the base leaves its continuation waiting");
  assert.equal(await accept.isDisabled(), false);
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-base-alone.png") });
  await accept.click();
  await until(() => text(doc, "fitted") === `${longer}四行目を足しました。`, "The continuation applies on the measured base");
  await pane.waitFor({ state: "hidden" });
  assert.equal(await status(extend), "accepted");

  // The agent withdraws the proposal under review. The review says so and offers only 閉じる, since nothing is left to
  // send back (B3).
  const withdrawn = await propose({ label: "ノートの案", edits: [notes("slide-1", "案")] });
  await pane.waitFor({ state: "visible" });
  await call("withdraw_proposal", { proposalId: withdrawn, reason: "依頼が変わったため" });
  await panel.locator(".pg-review-banner").filter({ hasText: "AI がこの提案を取り下げました（依頼が変わったため）。" }).waitFor();
  assert.equal(await accept.isDisabled(), true);
  assert.equal(await panel.getByRole("button", { name: "差し戻す", exact: true }).isVisible(), false);
  await page.screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review-withdrawn.png") });
  await panel.getByRole("button", { name: "閉じる", exact: true }).click();
  await pane.waitFor({ state: "hidden" });
  console.log(
    "VS Code: a chain sent back from its card says so once, a revision on its way to a comparison applies next, a measured base applied alone leaves its continuation, and a withdrawn review offers only 閉じる",
  );
}

/** The proposal whose review the view shows, if any. */
const reviewOf = (frame: Frame) => frame.locator("#app").getAttribute("data-review");

/** The text of an element of the first slide that holds it. */
function text(doc: ScenarioDocument, elementId: string): string | undefined {
  for (const slide of doc.deck.slides)
    for (const element of slide.elements)
      if (element.id === elementId && element.type === "shape")
        return element.text?.paragraphs
          .map((paragraph) => paragraph.inlines.map((inline) => (inline.type === "text" ? inline.text : "")).join(""))
          .join("\n");
  return undefined;
}

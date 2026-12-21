import assert from "node:assert/strict";
import { createFrame, createShape } from "@ptica/extension-office/model";
import type { Frame } from "playwright";
import * as vscode from "vscode";
import type { PticaTestApi } from "../src/extension.ts";
import { reviewClosed } from "./review.ts";
import type { ScenarioDocument } from "./scenario-document.ts";

type Tool = (
  name: string,
  args?: Record<string, unknown>,
) => Promise<{ version: number; proposalId?: string; proposals?: { id: string; label: string }[] }>;

/** The IDs of the elements on the first slide, sorted. */
const elementIds = (doc: ScenarioDocument) => doc.deck.slides[0]!.elements.map((element) => element.id).sort();

/**
 * VS Code's undo and redo go through while an accepted proposal waits for its measurement, and the accept fails instead.
 * VS Code drops the whole undo history of a document whose undo or redo throws, so refusing them would lose more than
 * the accept.
 */
export async function checkHistoryDuringAccept(frame: Frame, doc: ScenarioDocument, api: PticaTestApi, tool: Tool): Promise<void> {
  // A step of history to redo during the accept.
  const before = doc.deck;
  const redone = structuredClone(before);
  redone.slides[0]!.elements.push(createShape("redo-shape", "rect", createFrame(127000, 127000, 1000000, 1000000)));
  api.replaceDocument(doc.uri, redone);
  await vscode.commands.executeCommand("undo");
  assert.deepEqual(doc.deck, before);
  const withRedo = [...elementIds(doc), "redo-shape"].sort();
  // Hold the view's measurement. The review measures a new proposal, and its accept waits for the same measurement.
  // The view's listener hears a message before any listener added later, so hold the request where VS Code posts it.
  await frame.evaluate(() => {
    const post = window.postMessage;
    window.postMessage = (...args: Parameters<typeof post>) => {
      const message = args[0] as { kind?: string; method?: string } | null;
      if (message?.kind !== "request" || message.method !== "measure") return post.apply(window, args);
      window.postMessage = post;
      Object.assign(window, { releaseMeasurement: () => post.apply(window, args) });
    };
  });
  const label = "計測を待つ提案";
  // propose_edits returns once the review has the measured proposal, so read its ID from the deck.
  const proposing = tool("propose_edits", {
    baseVersion: (await tool("read_deck")).version,
    label,
    edits: [
      {
        type: "addTextBox",
        slideId: before.slides[0]!.id,
        id: "held-text",
        rect: { x: 28.35, y: 28.35, width: 7.87, height: 7.87 },
        text: "計測の途中でやり直す",
        autofit: "resizeShape",
      },
    ],
  });
  await frame.waitForFunction(() => "releaseMeasurement" in window);
  const proposalId = (await tool("read_deck")).proposals?.find((proposal) => proposal.label === label)?.id;
  assert.ok(proposalId);
  const accepting = api.viewRequest(doc.uri, "accept", { id: proposalId });
  await frame.waitForFunction(() => document.getElementById("app")!.inert);
  await vscode.commands.executeCommand("redo");
  assert.deepEqual(elementIds(doc), withRedo, "VS Code redoes while a proposal is being measured");
  await frame.evaluate(() => (window as unknown as { releaseMeasurement: () => void }).releaseMeasurement());
  // The accept comes back refused, with the reason the review shows, rather than as an error of the request.
  assert.match(((await accepting) as { ok: boolean; message?: string }).message ?? "", /during measurement/);
  await proposing;
  assert.deepEqual(elementIds(doc), withRedo, "the failed accept keeps the redone version");
  await vscode.commands.executeCommand("undo");
  assert.deepEqual(doc.deck, before, "the undo history stays");
  await api.viewRequest(doc.uri, "reject", { ids: [proposalId] });
  await frame.waitForFunction(reviewClosed);
  console.log("VS Code: an undo or redo during the measurement of an accept goes through, and the accept fails");
}

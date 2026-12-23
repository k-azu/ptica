import assert from "node:assert/strict";
import { setFlagsFromString } from "node:v8";
import { runInNewContext } from "node:vm";
import type { Browser } from "playwright";
import * as vscode from "vscode";
import { createDocument, testApi } from "./scenario-document.ts";
import { editorFrame, until } from "./wait.ts";

/**
 * Closing the editor of a document releases it. The extension once kept every document that it had opened, with its
 * images and versions, until VS Code ended.
 */
export async function checkRelease(root: vscode.Uri, browser: Browser): Promise<void> {
  const api = await testApi();
  // The extension host has no flag for this at its start. A new context sees the function that the flag adds.
  setFlagsFromString("--expose_gc");
  const collect = runInNewContext("gc") as () => void;
  const open = async (name: string) => {
    const uri = vscode.Uri.joinPath(root, "release", `${name}.ptica`);
    await createDocument(uri);
    await editorFrame(browser, name);
    const held = api.held(uri);
    assert.ok(held, "the extension holds a document while it is open");
    return held;
  };
  const closed = await open("closed");
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  // VS Code itself still points at the editor closed last until another one opens.
  await open("next");
  await until(() => {
    collect();
    return !closed.deref();
  }, "Closing its editor releases a document");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  console.log("VS Code: closing the editor of a document releases it");
}

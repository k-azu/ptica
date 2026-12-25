import assert from "node:assert/strict";
import { readdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { chromium } from "playwright";
import * as vscode from "vscode";
import { bridgeRequest } from "../src/bridge.ts";
import { createDocument, openDocument } from "./scenario-document.ts";
import { findFrame, hasElement, until, untilEqual } from "./wait.ts";

const WRITTEN = [
  [".ptica/bin/mcp.cjs", "新規"],
  [".mcp.json", "変更"],
  [".codex/config.toml", "新規"],
  [".agents/skills/ptica/SKILL.md", "新規"],
  [".claude/skills/ptica/SKILL.md", "新規"],
  [".gitignore", "新規"],
  [".ptica/setup-state.json", "新規"],
];

/** The person connects an agent from the AI tab of a project that has no settings for one. */
export async function checkConnectAgent(root: vscode.Uri): Promise<void> {
  const files = async () => (await readdir(root.fsPath, { recursive: true, withFileTypes: true })).filter((entry) => entry.isFile());
  const names = async () => (await files()).map((entry) => join(entry.parentPath, entry.name).slice(root.fsPath.length + 1)).sort();
  const mcp = join(root.fsPath, ".mcp.json");
  const other = { mcpServers: { other: { command: "other" } } };
  await writeFile(mcp, JSON.stringify(other));
  await createDocument(vscode.Uri.joinPath(root, "deck.ptica"));
  const browser = await chromium.connectOverCDP(`http://127.0.0.1:${process.env.PTICA_DEBUG_PORT}`);
  try {
    for (const context of browser.contexts()) for (const page of context.pages()) await page.setViewportSize({ width: 1600, height: 1000 });
    const frame = await findFrame(browser, hasElement(".pg-tab"), "the view of the document opens");
    if (!(await frame.getByRole("tab", { name: "AI", exact: true }).isVisible())) await frame.locator(".pg-panel-toggle").click();
    await frame.getByRole("tab", { name: "AI", exact: true }).click();
    const connect = frame.getByRole("button", { name: "AI をつなぐ", exact: true });
    await connect.waitFor();
    const before = await names();
    await connect.click();
    const window = frame.getByRole("dialog", { name: "書き込むファイル", exact: true });
    await untilEqual(
      () => window.locator("li").evaluateAll((rows) => rows.map((row) => [...row.children].map((part) => part.textContent))),
      WRITTEN,
      "the window lists each file that the setup writes",
    );
    assert.deepEqual(await names(), before, "nothing is written before the person agrees");
    assert.deepEqual(JSON.parse(await readFile(mcp, "utf8")), other);
    await window.getByRole("button", { name: "書き込む", exact: true }).click();
    await connect.waitFor({ state: "hidden" });
    assert.deepEqual(await names(), [...new Set([...before, ...WRITTEN.map(([path]) => path!)])].sort(), "it writes those files alone");
    const { mcpServers } = JSON.parse(await readFile(mcp, "utf8")) as { mcpServers: Record<string, { args: string[] }> };
    assert.deepEqual(Object.keys(mcpServers), ["other", "ptica"]);
    await frame.locator(".pg-notice-text", { hasText: "設定を書き込みました" }).waitFor();

    // Without the settings, an agent that comes by itself is one that is connected.
    await writeFile(mcp, JSON.stringify(other));
    await writeFile(join(root.fsPath, ".codex/config.toml"), "");
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
    await openDocument(vscode.Uri.joinPath(root, "deck.ptica"));
    const again = await findFrame(browser, hasElement(".pg-connect-agent:not([hidden])"), "the view offers the connection again");
    await bridgeRequest(root.fsPath, "/tools");
    await until(() => again.locator(".pg-connect-agent").evaluate((button: HTMLElement) => button.hidden), "the view hears of the agent");
    console.log("VS Code: the AI tab connects an agent after showing the files, and offers it only while none is connected");
  } finally {
    await browser.close();
  }
}

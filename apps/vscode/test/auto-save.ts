import assert from "node:assert/strict";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  type Slide,
} from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { bridgeRequest } from "../src/bridge.ts";
import { decodeProject, encodeProject } from "../src/project.ts";

const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));
async function waitFor(check: () => Promise<boolean>, message: string): Promise<void> {
  for (let i = 0; i < 100; i++) {
    if (await check()) return;
    await sleep(100);
  }
  assert.fail(message);
}
export async function checkAutoSave(root: vscode.Uri, browser: Browser): Promise<void> {
  const settings = vscode.workspace.getConfiguration();
  const keys = ["files.autoSave", "files.autoSaveDelay", "cupptx.autoSave", "cupptx.autoSaveDelay"];
  const before = keys.map((key) => settings.inspect(key)?.workspaceValue);
  const others: vscode.TextDocument[] = [];
  const opened: vscode.Uri[] = [];
  try {
    await settings.update("files.autoSave", "off", vscode.ConfigurationTarget.Workspace);
    await settings.update("cupptx.autoSave", "off", vscode.ConfigurationTarget.Workspace);
    await settings.update("cupptx.autoSaveDelay", 500, vscode.ConfigurationTarget.Workspace);
    for (const name of ["対象外.txt", "対象外.json"]) {
      const uri = vscode.Uri.joinPath(root, name);
      await vscode.workspace.fs.writeFile(uri, Buffer.from(name.endsWith("json") ? "{}" : "original"));
      const doc = await vscode.workspace.openTextDocument(uri);
      const edit = new vscode.WorkspaceEdit();
      edit.insert(uri, new vscode.Position(0, 0), " ");
      assert.ok(await vscode.workspace.applyEdit(edit));
      others.push(doc);
    }
    for (const extension of ["cupptx", "cupptx.json"]) {
      const otherBytes = await Promise.all(others.map((doc) => vscode.workspace.fs.readFile(doc.uri)));
      for (const doc of others) {
        const edit = new vscode.WorkspaceEdit();
        edit.insert(doc.uri, new vscode.Position(0, 0), " ");
        assert.ok(await vscode.workspace.applyEdit(edit));
      }
      const uri = vscode.Uri.joinPath(root, `slides/自動保存.${extension}`);
      const deck = createEmptyDeck();
      const shape = createShape("text", "rect", createFrame(500000, 500000, 4000000, 1000000));
      shape.text = createTextBody([createParagraph([createTextRun("保存テスト")])]);
      deck.slides = [createSlide("slide-1", [shape])];
      const archive = extension === "cupptx";
      await vscode.workspace.fs.writeFile(uri, archive ? saveDocument(deck, {}) : Buffer.from(encodeProject(deck)));
      await vscode.commands.executeCommand("vscode.openWith", uri, archive ? "cupptx.archive" : "cupptx.editor");
      opened.push(uri);
      const call = (name: string, args: Record<string, unknown> = {}) =>
        bridgeRequest(root.fsPath, "/call", { name, arguments: { document: uri.toString(), ...args } });
      const read = async () => (await call("read_deck", { includeModel: true, slideId: "slide-1" })) as { version: number; slide: Slide };
      await read();
      const disk = async (): Promise<Deck> => {
        const bytes = await vscode.workspace.fs.readFile(uri);
        return archive ? loadDocument(bytes).deck : decodeProject(Buffer.from(bytes).toString());
      };
      const notes = async () => (await disk()).slides[0]!.notes;
      const editNotes = async (notes: string) => {
        const proposal = (await call("propose_edits", {
          baseVersion: (await read()).version,
          label: "自動保存の検証",
          edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes } }],
        })) as { proposalId: string };
        await vscode.commands.executeCommand("cupptx.acceptProposal", proposal.proposalId);
      };
      const clean = () =>
        !vscode.window.tabGroups.all
          .flatMap((group) => group.tabs)
          .find(
            (tab) =>
              (tab.input instanceof vscode.TabInputCustom || tab.input instanceof vscode.TabInputText) &&
              tab.input.uri.toString() === uri.toString(),
          )?.isDirty;
      // 保存中のZIPを読まず、保存完了後の内容と未保存表示を照合する。
      const saved = (value: string) =>
        waitFor(async () => clean() && (await notes()) === value, `${extension}: 自動保存して未保存表示を消す`);
      await editNotes("無効な間の変更");
      await sleep(800);
      assert.equal(await notes(), "", "専用設定がoffなら保存しない");
      await settings.update("cupptx.autoSave", "afterDelay", vscode.ConfigurationTarget.Workspace);
      await saved("無効な間の変更");
      await editNotes("有効な間の変更");
      await saved("有効な間の変更");
      await vscode.commands.executeCommand("undo");
      await saved("無効な間の変更");
      await vscode.commands.executeCommand("redo");
      await saved("有効な間の変更");
      assert.ok(
        others.every((doc) => doc.isDirty),
        "通常のテキストとJSONは自動保存しない",
      );
      for (let i = 0; i < others.length; i++) assert.deepEqual(await vscode.workspace.fs.readFile(others[i]!.uri), otherBytes[i]);

      let frame: Frame | undefined;
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const candidate of page.frames()) {
            if (
              await candidate
                .locator('.pg-canvas [data-element-id="text"]')
                .count()
                .catch(() => 0)
            )
              frame = candidate;
          }
      assert.ok(frame);
      await settings.update("cupptx.autoSave", "off", vscode.ConfigurationTarget.Workspace);
      await editNotes("IME確定待ち");
      await frame.locator('.pg-canvas [data-element-id="text"]').first().dblclick();
      const editable = frame.locator('[contenteditable="true"]');
      await editable.focus();
      await editable.evaluate((node) => node.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })));
      await settings.update("cupptx.autoSave", "afterDelay", vscode.ConfigurationTarget.Workspace);
      await sleep(1200);
      assert.equal(await notes(), "有効な間の変更", "IME変換中は保存を延期する");
      await editable.evaluate((node) => node.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "確定" })));
      await saved("IME確定待ち");
      const afterIme = (await disk()).slides[0]!.elements[0]!;
      assert.ok(
        afterIme.type === "shape" &&
          afterIme.text?.paragraphs.some((p) => p.inlines.some((i) => i.type === "text" && i.text.includes("確定"))),
      );
      await frame.page().keyboard.press("Escape");

      // 標準afterDelayに任せる間は専用の準備要求を送らない。
      const requests = await frame.evaluateHandle(() => {
        let count = 0;
        const listener = (event: MessageEvent) => {
          if (event.data?.method === "auto_save_ready") count++;
        };
        window.addEventListener("message", listener);
        return { count: () => count, dispose: () => window.removeEventListener("message", listener) };
      });
      await settings.update("files.autoSaveDelay", 300, vscode.ConfigurationTarget.Workspace);
      await settings.update("files.autoSave", "afterDelay", vscode.ConfigurationTarget.Workspace);
      await editNotes("標準自動保存");
      await saved("標準自動保存");
      assert.equal(
        await requests.evaluate((watch) => {
          watch.dispose();
          return watch.count();
        }),
        0,
      );
      await requests.dispose();
      await settings.update("files.autoSave", "off", vscode.ConfigurationTarget.Workspace);
      await settings.update("cupptx.autoSave", "off", vscode.ConfigurationTarget.Workspace);
      await editNotes("停止後の変更");
      await sleep(800);
      assert.equal(await notes(), "標準自動保存", "設定変更で自動保存を停止できる");
      await vscode.workspace.save(uri);
      await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
      console.log(`VSCode実機: ${extension}の専用afterDelay・Undo/Redo・IME延期・対象外ファイル・標準保存への委譲・無効化が合格`);
    }
  } finally {
    for (const uri of opened) await vscode.workspace.save(uri);
    for (const doc of others) await doc.save();
    for (let i = 0; i < keys.length; i++) await settings.update(keys[i]!, before[i], vscode.ConfigurationTarget.Workspace);
  }
}

import assert from "node:assert/strict";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createSlide, createTable, createTextRun, type Slide } from "@ptica/extension-office/model";
import { exportPptx } from "@ptica/extension-office/pptx";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { bridgeRequest } from "../src/bridge.ts";
import { testApi } from "./scenario-document.ts";

export async function checkArchive(root: vscode.Uri, browser: Browser): Promise<void> {
  const uri = vscode.Uri.joinPath(root, "slides/画像同梱.ptica");
  const call = (name: string, args: Record<string, unknown> = {}) =>
    bridgeRequest(root.fsPath, "/call", { name, arguments: { document: uri.toString(), ...args } });
  await vscode.commands.executeCommand("ptica.newDocument", { target: uri });
  const read = async () => (await call("read_deck", { includeModel: true, slideId: "slide-1" })) as { version: number; slide: Slide };
  const waitDirty = async (dirty: boolean) => {
    for (let i = 0; i < 50 && vscode.window.tabGroups.activeTabGroup.activeTab?.isDirty !== dirty; i++)
      await new Promise((resolve) => setTimeout(resolve, 20));
    const tab = vscode.window.tabGroups.activeTabGroup.activeTab!;
    assert.ok(tab.input instanceof vscode.TabInputCustom);
    assert.equal(tab.input.uri.toString(), uri.toString());
    assert.equal(tab.isDirty, dirty);
  };
  const original = await vscode.workspace.fs.readFile(uri);
  const initial = await read();
  assert.equal(loadDocument(original).deck.slides.length, 1);
  const proposal = (await call("propose_edits", {
    baseVersion: initial.version,
    label: "バイナリ文書の編集",
    edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "AIからの変更" } }],
  })) as { proposalId: string };
  assert.equal((await read()).slide.notes, "", "未承認の提案で文書を変えない");
  await vscode.commands.executeCommand("ptica.acceptProposal", proposal.proposalId);
  assert.equal((await read()).slide.notes, "AIからの変更");
  await waitDirty(true);
  assert.deepEqual(await vscode.workspace.fs.readFile(uri), original, "編集ごとにZIPを書き直さない");
  await vscode.commands.executeCommand("undo");
  assert.equal((await read()).slide.notes, "");
  await vscode.commands.executeCommand("redo");
  assert.equal((await read()).slide.notes, "AIからの変更");

  let frame: Frame | undefined;
  for (const context of browser.contexts())
    for (const page of context.pages())
      for (const candidate of page.frames())
        if (
          await candidate
            .locator(".pg-document-title")
            .filter({ hasText: "画像同梱" })
            .count()
            .catch(() => 0)
        )
          frame = candidate;
  assert.ok(frame);
  const assetFiles = async () => {
    try {
      return await vscode.workspace.fs.readDirectory(vscode.Uri.joinPath(root, "slides/assets"));
    } catch (error) {
      if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return [];
      throw error;
    }
  };
  const beforeFiles = await assetFiles();
  const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==", "base64");
  const choosing = frame.page().waitForEvent("filechooser");
  await frame.getByRole("button", { name: "画像を挿入", exact: true }).click();
  await (await choosing).setFiles({ name: "archive.png", mimeType: "image/png", buffer: png });
  for (let i = 0; i < 50 && !(await read()).slide.elements.some((el) => el.type === "image"); i++)
    await new Promise((resolve) => setTimeout(resolve, 100));
  const withImage = (await read()).slide;
  assert.ok(withImage.elements.some((el) => el.type === "image"));
  await vscode.commands.executeCommand("undo");
  assert.ok(!(await read()).slide.elements.some((el) => el.type === "image"));
  await vscode.commands.executeCommand("redo");
  assert.deepEqual((await read()).slide, withImage);
  await vscode.commands.executeCommand("workbench.action.files.save");
  assert.equal(vscode.window.tabGroups.activeTabGroup.activeTab!.isDirty, false);
  const saved = loadDocument(await vscode.workspace.fs.readFile(uri));
  assert.deepEqual(saved.deck.slides[0], withImage);
  assert.deepEqual(Buffer.from(saved.images[saved.deck.assets[0]!.id]!), png);
  assert.deepEqual(await assetFiles(), beforeFiles, "外部の画像ファイルを作らない");

  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  const list = (await bridgeRequest(root.fsPath, "/call", { name: "list_documents", arguments: {} })) as {
    documents: { document: string; open: boolean }[];
  };
  assert.ok(list.documents.some((d) => d.document === uri.toString() && !d.open));
  await vscode.commands.executeCommand("vscode.open", uri);
  assert.deepEqual((await read()).slide, withImage, "通常のファイルを開く操作でバイナリエディタへ戻れる");
  const reopened = await read();
  const next = (await call("propose_edits", {
    baseVersion: reopened.version,
    label: "破棄する変更",
    edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "破棄する" } }],
  })) as { proposalId: string };
  await vscode.commands.executeCommand("ptica.acceptProposal", next.proposalId);
  await waitDirty(true);
  await vscode.commands.executeCommand("workbench.action.files.revert");
  // VSCodeの破棄コマンドはCustomDocumentの非同期再読込を待たずに戻る。
  for (let i = 0; i < 50 && (await read()).slide.notes !== withImage.notes; i++) await new Promise((resolve) => setTimeout(resolve, 20));
  assert.deepEqual((await read()).slide, withImage);
  assert.equal(vscode.window.tabGroups.activeTabGroup.activeTab!.isDirty, false);
  const created = (await bridgeRequest(root.fsPath, "/call", {
    name: "create_document",
    arguments: { path: "slides/AI作成.ptica" },
  })) as { document: string };
  assert.equal(loadDocument(await vscode.workspace.fs.readFile(vscode.Uri.parse(created.document))).deck.slides.length, 1);
  await checkImportBesideOtherEditor(root);
  await checkImportOverOpenDocument(root);
  await checkExportOverOpenDocument(root);
  console.log("VSCode実機: .pticaの新規作成・画像挿入・AI提案・Undo/Redo・単一ファイル保存・再読込・変更の破棄が合格");
}

/** An export over another document open in the slide editor would leave that document with its version. */
async function checkExportOverOpenDocument(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const other = createEmptyDeck();
  other.slides.push(createSlide("other-slide"));
  const target = vscode.Uri.joinPath(root, "slides", "export-target.ptica");
  const bytes = saveDocument(other, {});
  await vscode.workspace.fs.writeFile(target, bytes);
  const source = vscode.Uri.joinPath(root, "slides", "export-source.ptica");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("source-slide"));
  await vscode.workspace.fs.writeFile(source, saveDocument(deck, {}));
  await vscode.commands.executeCommand("vscode.openWith", target, "ptica.archive");
  await vscode.commands.executeCommand("vscode.openWith", source, "ptica.archive", vscode.ViewColumn.Beside);
  const errors = api.errors().length;
  await vscode.commands.executeCommand("ptica.exportDocument", target);
  assert.match(api.errors().slice(errors).join("\n"), /is open in an editor/, "an export over another open document is refused");
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(target)), bytes, "the file of the other document stays as it is");
  // A name that differs only in case names the same file where the file system ignores case, and another file elsewhere.
  const variant = vscode.Uri.joinPath(root, "slides", "Export-Target.ptica");
  const ignoresCase = await vscode.workspace.fs.stat(variant).then(
    () => true,
    () => false,
  );
  const beforeVariant = api.errors().length;
  await vscode.commands.executeCommand("ptica.exportDocument", variant);
  if (ignoresCase) {
    assert.match(
      api.errors().slice(beforeVariant).join("\n"),
      /is open in an editor/,
      "an export over an open document under other cases is refused",
    );
    assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(target)), bytes);
  } else {
    assert.deepEqual(api.errors().slice(beforeVariant), [], "a name that differs in case from an open document is another file");
    assert.equal(loadDocument(await vscode.workspace.fs.readFile(variant)).deck.slides[0]!.id, "source-slide");
    await vscode.workspace.fs.delete(variant);
  }
  // The editor of .ptica.json documents reads JSON text, so an archive is not exported under that name, nor a PPTX
  // under the name of a slide document, nor KPI JSON under the name of a .ptica.json document.
  const json = vscode.Uri.joinPath(root, "slides", "export-target.ptica.json");
  await vscode.workspace.fs.writeFile(json, new TextEncoder().encode("{}"));
  await vscode.commands.executeCommand("ptica.exportDocument", json);
  await vscode.commands.executeCommand("ptica.exportPptx", target);
  await vscode.commands.executeCommand("ptica.exportWith", "example.kpi.json", json);
  const refused = api.errors().slice(errors).join("\n");
  assert.match(refused, /Export to a \.ptica file/, "an archive is not exported to a .ptica.json file");
  assert.match(refused, /Export to a \.pptx file/, "a PPTX is not exported to a .ptica file");
  assert.match(refused, /Export to a \.json file that is not a \.ptica\.json document/, "KPI JSON is not exported to a .ptica.json file");
  assert.equal(new TextDecoder().decode(await vscode.workspace.fs.readFile(json)), "{}");
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(target)), bytes);
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
}

/** An import over a document open in the slide editor would leave the document with its version. */
async function checkImportOverOpenDocument(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const imported = createEmptyDeck();
  imported.slides.push(createSlide("imported-slide"));
  const pptx = vscode.Uri.joinPath(root, "over-open.pptx");
  const target = vscode.Uri.joinPath(root, "slides", "over-open.ptica");
  await vscode.workspace.fs.writeFile(pptx, exportPptx(imported).data);
  const open = createEmptyDeck();
  open.slides.push(createSlide("open-slide"));
  const bytes = saveDocument(open, {});
  await vscode.workspace.fs.writeFile(target, bytes);
  await vscode.commands.executeCommand("vscode.openWith", target, "ptica.archive");
  const errors = api.errors().length;
  await vscode.commands.executeCommand("ptica.importPptx", pptx, target);
  assert.match(api.errors().slice(errors).join("\n"), /is open in an editor/, "an import over an open document is refused");
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(target)), bytes, "the file of the open document stays as it is");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  // A renamed document waits in its tab behind another editor to open at the new path with its history, which would
  // take the place of the imported file.
  const waiting = vscode.Uri.joinPath(root, "slides", "waiting.ptica");
  const renamed = vscode.Uri.joinPath(root, "slides", "waiting-renamed.ptica");
  const waitingBytes = saveDocument(open, {});
  await vscode.workspace.fs.writeFile(waiting, waitingBytes);
  await vscode.commands.executeCommand("vscode.openWith", waiting, "ptica.archive");
  const front = vscode.Uri.joinPath(root, "front-of-waiting.txt");
  await vscode.workspace.fs.writeFile(front, new TextEncoder().encode("in front"));
  await vscode.window.showTextDocument(front, { preview: false });
  const rename = new vscode.WorkspaceEdit();
  rename.renameFile(waiting, renamed);
  assert.ok(await vscode.workspace.applyEdit(rename));
  const tabAt = (uri: vscode.Uri) =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .some(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === uri.toString());
  for (let i = 0; i < 100 && !tabAt(renamed); i++) await new Promise((resolve) => setTimeout(resolve, 20));
  assert.ok(tabAt(renamed) && !api.document(renamed), "the renamed document waits in its tab");
  await vscode.commands.executeCommand("ptica.importPptx", pptx, renamed);
  assert.match(
    api.errors().slice(errors).join("\n"),
    /waiting-renamed\.ptica is open in an editor/,
    "an import into the path of a waiting document is refused",
  );
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(renamed)), waitingBytes, "the renamed file stays as it is");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  // The import writes a .ptica archive, which the slide editor does not open under a .ptica.json name.
  const json = vscode.Uri.joinPath(root, "slides", "imported.ptica.json");
  await vscode.workspace.fs.writeFile(json, new TextEncoder().encode("{}"));
  await vscode.commands.executeCommand("ptica.importPptx", pptx, json);
  assert.match(api.errors().slice(errors).join("\n"), /Import into a \.ptica file/, "an import into a .ptica.json file is refused");
  assert.equal(new TextDecoder().decode(await vscode.workspace.fs.readFile(json)), "{}", "the .ptica.json file stays as it is");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
}

/**
 * Import PPTX saves the row heights of its tables through the same check as the save button. VS Code would also save
 * another editor of the file, such as a hex editor with its own copy, so the save stops while one is open.
 */
async function checkImportBesideOtherEditor(root: vscode.Uri): Promise<void> {
  const api = await testApi();
  const deck = createEmptyDeck();
  const table = createTable("low-table", createFrame(0, 0, 6000000, 20000), 2, 2);
  table.cells[0]!.text.paragraphs[0]!.inlines = [createTextRun("取り込んだ表の本文", { size: 2400 })];
  deck.slides.push(createSlide("low-slide", [table]));
  const pptx = vscode.Uri.joinPath(root, "beside-other.pptx");
  const target = vscode.Uri.joinPath(root, "slides", "beside-other.ptica");
  await vscode.workspace.fs.writeFile(pptx, exportPptx(deck).data);
  await vscode.workspace.fs.writeFile(target, saveDocument(createEmptyDeck(), {}));
  // The Markdown preview of VS Code stands in for another editor of the file.
  await vscode.commands.executeCommand("vscode.openWith", target, "vscode.markdown.preview.editor");
  assert.ok(
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .some(({ input }) => input instanceof vscode.TabInputCustom && input.viewType === "vscode.markdown.preview.editor"),
  );
  const errors = api.errors().length;
  await vscode.commands.executeCommand("ptica.importPptx", pptx, target);
  assert.match(
    api.errors().slice(errors).join("\n"),
    /also open in another editor/,
    "the import stops its save while another editor is open",
  );
  assert.equal(loadDocument(await vscode.workspace.fs.readFile(target)).deck.slides[0]!.elements[0]!.frame.cy, table.frame.cy);
  assert.equal(api.document(target)?.dirty, true, "the row heights stay unsaved");
  await vscode.commands.executeCommand("vscode.openWith", target, "ptica.archive");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
}

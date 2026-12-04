import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { CHART_ID } from "@ptica/extension-chart";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import * as vscode from "vscode";
import { images as sampleImages } from "../../../packages/ooxml/examples/sample-deck.ts";

import { bridgeRequest } from "../src/bridge.ts";
import { decodeProject, encodeProject } from "../src/project.ts";
import { ToolError } from "../src/tool-error.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";

export async function checkDocuments(root: vscode.Uri): Promise<void> {
  const call = (name: string, args: Record<string, unknown> = {}) => bridgeRequest(root.fsPath, "/call", { name, arguments: args });
  const api = await testApi();
  const uriA = vscode.Uri.joinPath(root, "slides/企画書.ptica");
  await vscode.commands.executeCommand("ptica.newDocument", { target: uriA });
  const b = (await call("create_document", { path: "slides/報告書.ptica" })) as { document: string; version: number };
  assert.equal(b.version, 0);
  const a = uriA.toString();
  const raw = createEmptyDeck();
  raw.slides.push(createSlide("unopened"));
  // A .ptica.json document from an older version opens and edits like a .ptica one.
  const uriC = vscode.Uri.joinPath(root, "slides/未表示.ptica.json");
  await vscode.workspace.fs.writeFile(uriC, Buffer.from(encodeProject(raw)));
  const closedArchive = vscode.Uri.joinPath(root, "slides/unopened.ptica");
  const internalArchive = vscode.Uri.joinPath(root, ".ptica/internal.ptica");
  const archiveBytes = saveDocument(raw, {});
  await vscode.workspace.fs.writeFile(closedArchive, archiveBytes);
  await vscode.workspace.fs.writeFile(internalArchive, archiveBytes);
  // Names whose extensions have other letter cases are documents too.
  const upperArchive = vscode.Uri.joinPath(root, "slides/Closed.PTICA");
  const upperJson = vscode.Uri.joinPath(root, "slides/Closed.Ptica.JSON");
  await vscode.workspace.fs.writeFile(upperArchive, archiveBytes);
  await vscode.workspace.fs.writeFile(upperJson, Buffer.from(encodeProject(raw)));
  const list = (await call("list_documents")) as { documents: { document: string; path: string; open: boolean }[] };
  for (const upper of [upperArchive, upperJson])
    assert.ok(
      list.documents.some((d) => d.document === upper.toString() && !d.open),
      `list_documents finds ${upper.path.split("/").pop()}`,
    );
  // open_document picks the editor by the extension without its case.
  await call("open_document", { document: upperArchive.toString() });
  const upperTab = vscode.window.tabGroups.all
    .flatMap((group) => group.tabs)
    .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === upperArchive.toString())?.input;
  assert.equal(
    (upperTab as vscode.TabInputCustom | undefined)?.viewType,
    "ptica.archive",
    "a .PTICA file opens in the editor of .ptica files",
  );
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  assert.ok(list.documents.some((d) => d.document === uriC.toString() && !d.open));
  assert.ok(list.documents.some((d) => d.document === closedArchive.toString() && !d.open));
  assert.ok(!list.documents.some((d) => d.document === internalArchive.toString()));
  // 評価のワークスペースは、製品のlist_documentsと同じ形のURIをAIへ渡す。
  for (const { document, path } of list.documents)
    assert.equal(document.slice(document.length - encodedPath(path).length), encodedPath(path), "評価と製品で文書URIの形が同じ");
  for (const name of ["報告 (改訂)!版*~'.ptica.json", "a+b&c=d,e;f@g$h.ptica.json"])
    assert.ok(
      vscode.Uri.joinPath(root, "slides", name)
        .toString()
        .endsWith(`/slides/${encodedPath(name)}`),
      `URIのエンコード: ${name}`,
    );
  const opened = (await call("open_document", { document: uriC.toString() })) as { document: string };
  assert.equal(opened.document, uriC.toString());
  const docA = new ScenarioDocument(api, uriA);
  const docB = new ScenarioDocument(api, vscode.Uri.parse(b.document));
  const beforeA = docA.getText();
  const beforeB = docB.getText();
  const pa = (await call("propose_edits", {
    document: a,
    baseVersion: 0,
    label: "企画書の編集",
    edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "企画書だけの変更" } }],
  })) as { proposalId: string };
  const pb = (await call("propose_edits", {
    document: b.document,
    baseVersion: 0,
    label: "報告書の編集",
    edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "報告書だけの変更" } }],
  })) as { proposalId: string };
  await call("open_document", { document: a });
  await vscode.commands.executeCommand("ptica.acceptProposal", pa.proposalId);
  assert.equal(decodeProject(docA.getText()).slides[0]!.notes, "企画書だけの変更");
  assert.equal(docB.getText(), beforeB, "別文書の未承認提案は確定しない");
  await call("read_deck", { document: b.document, proposalId: pb.proposalId });
  await vscode.commands.executeCommand("undo");
  assert.equal(docA.getText(), beforeA);
  assert.equal(docB.getText(), beforeB);
  await call("open_document", { document: b.document });
  await vscode.commands.executeCommand("ptica.acceptProposal", pb.proposalId);
  assert.equal(decodeProject(docB.getText()).slides[0]!.notes, "報告書だけの変更");
  assert.equal(docA.getText(), beforeA);
  // 検査のtext-overflowに付くfitTextをそのまま提案すると、編集画面の計測で枠が広がる。
  const cramped = (await call("propose_edits", {
    document: b.document,
    baseVersion: 1,
    label: "狭い枠",
    edits: [
      {
        type: "addContent",
        slideId: "slide-1",
        content: { type: "shape", id: "divider", geometry: "rect", text: "", x: 48, y: 34, width: 300, height: 1 },
      },
      {
        type: "addContent",
        slideId: "slide-1",
        content: { type: "text", id: "cramped", text: "一行目\n二行目\n三行目", x: 48, y: 48, width: 300, height: 10, autofit: "none" },
      },
    ],
  })) as { proposalId: string };
  await vscode.commands.executeCommand("ptica.acceptProposal", cramped.proposalId);
  const report = (await call("inspect_slide", { document: b.document, slideId: "slide-1" })) as {
    version: number;
    issues: { code: string; elementId: string; suggestions: { edit?: unknown }[] }[];
  };
  const overflow = report.issues.find((i) => i.code === "text-overflow" && i.elementId === "cramped");
  assert.ok(!report.issues.some((i) => i.code === "text-overflow" && i.elementId === "divider"), "文字のない区切り線ははみ出しとしない");
  const fix = overflow?.suggestions.find((s) => s.edit)?.edit;
  assert.deepEqual(fix, { type: "fitText", slideId: "slide-1", elementIds: ["cramped"] });
  const fitted = (await call("propose_edits", { document: b.document, baseVersion: report.version, label: "収める", edits: [fix] })) as {
    proposalId: string;
  };
  await vscode.commands.executeCommand("ptica.acceptProposal", fitted.proposalId);
  const after = (await call("inspect_slide", { document: b.document, slideId: "slide-1" })) as { issues: { elementId: string }[] };
  assert.ok(!after.issues.some((i) => i.elementId === "cramped"), JSON.stringify(after.issues));
  const accepted = (await call("render_slide", { document: b.document, slideId: "slide-1", proposalId: pb.proposalId })) as {
    status: string;
    proposalId: string;
    version: number;
    nextBaseVersion: number;
  };
  assert.equal(accepted.status, "accepted");
  assert.equal(accepted.proposalId, pb.proposalId);
  assert.ok(accepted.nextBaseVersion > accepted.version);
  for (const name of ["render_slide", "inspect_slide"]) {
    const args = { document: b.document, slideId: "slide-1", proposalId: pb.proposalId };
    // 現在の版を渡すと、提案が承認された版を示して拒否する。
    await assert.rejects(
      () => call(name, { ...args, version: accepted.nextBaseVersion }),
      (error: unknown) =>
        error instanceof ToolError &&
        error.body.code === "stale-version" &&
        error.message.includes(`was accepted at version ${accepted.version}`),
    );
    const snapshot = (await call(name, { ...args, version: accepted.version })) as { version: number };
    assert.equal(snapshot.version, accepted.version);
  }
  const empty = (await call("create_document", { path: "slides/雛形.ptica", template: "empty" })) as { document: string };
  const outline = (await call("read_deck", { document: empty.document })) as { slides: unknown[]; designs?: { layouts: unknown[] } };
  assert.deepEqual(outline.slides, []);
  assert.deepEqual(outline.designs?.layouts ?? [], []);
  // 空の文書に、ptだけで独自マスター・レイアウトの入力枠を作り、スライドへ適用する。
  const background = { kind: "solid", color: { kind: "theme", value: "lt1" } };
  const mono = process.platform === "linux" ? "DejaVu Sans Mono" : "Courier New";
  const theme = createEmptyDeck().theme;
  theme.fonts.minor = { latin: mono, eastAsian: mono };
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 8 8"><circle cx="4" cy="4" r="3"/></svg>';
  const design = (await call("propose_edits", {
    document: empty.document,
    baseVersion: 0,
    label: "独自マスター",
    edits: [
      { type: "upsertSlideMaster", master: { id: "brand", name: "ブランド", theme, background, elements: [] } },
      { type: "upsertMasterLayout", layout: { id: "cover", masterId: "brand", name: "表紙", background, elements: [] } },
      {
        type: "addDesignContent",
        designId: "cover",
        placeholder: "title",
        content: { type: "text", id: "cover.title", text: "", x: 60, y: 160, width: 600, height: 80, fontSize: 40 },
      },
      { type: "addDesignContent", designId: "brand", content: { type: "svg", id: "brand.logo", x: 20, y: 20, width: 12, height: 12, svg } },
      {
        type: "addDesignContent",
        designId: "cover",
        content: {
          type: "custom",
          id: "cover.chart",
          x: 80,
          y: 30,
          width: 100,
          height: 60,
          extension: CHART_ID,
          input: {
            kind: "bar",
            title: "売上",
            categories: ["A"],
            series: [{ name: "実績", values: [1], color: { kind: "theme", value: "accent1" } }],
          },
        },
      },
      { type: "addSlide", id: "cover-1", masterLayoutId: "cover" },
      { type: "addTable", slideId: "cover-1", id: "table", rect: { x: 60, y: 260, width: 600, height: 80 }, rows: 2, columns: 2 },
    ],
  })) as { proposalId: string };
  await vscode.commands.executeCommand("ptica.acceptProposal", design.proposalId);
  const uri = vscode.Uri.parse(empty.document);
  assert.ok(await vscode.workspace.save(uri));
  const { deck, images } = loadDocument(await vscode.workspace.fs.readFile(uri));
  assert.deepEqual(deck, decodeProject(new ScenarioDocument(api, uri).getText()));
  const logo = deck.masters![0]!.elements.find((el) => el.id === "brand.logo");
  assert.ok(logo?.type === "image" && logo.vectorAssetId);
  assert.equal(Buffer.from(images[logo.vectorAssetId]!).toString(), svg);
  assert.deepEqual([...images[logo.assetId]!.slice(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
  const chart = deck.masterLayouts![0]!.elements.find((el) => el.id === "cover.chart");
  assert.ok(chart?.type === "custom" && chart.extension === CHART_ID);
  const designed = (await call("read_deck", { document: empty.document, slideId: "cover-1", includePt: true })) as {
    version: number;
    pt: { slides: { elements: { elementId: string; x: number; y: number; width: number; placeholder?: string }[] }[] };
  };
  assert.deepEqual(
    designed.pt.slides[0]!.elements.map((el) => [el.placeholder ?? el.elementId, el.x, el.y, el.width]),
    [
      ["title", 60, 160, 600],
      ["table", 60, 260, 600],
    ],
  );
  const sample = { type: "text", text: "iiii ".repeat(30).trim(), width: 140, fontSize: 18, autofit: "none" };
  const measured = (await call("propose_edits", {
    document: empty.document,
    baseVersion: designed.version,
    label: "原本フォントの計測",
    edits: [
      { id: "theme-text" },
      { id: "mono-text", fontFamily: mono },
      { id: "sans-text", fontFamily: process.platform === "linux" ? "DejaVu Sans" : "Arial" },
    ].map((font) => ({ type: "addContent", slideId: "cover-1", content: { ...sample, ...font } })),
  })) as { proposalId: string };
  const sizes = (await call("read_deck", {
    document: empty.document,
    proposalId: measured.proposalId,
    slideId: "cover-1",
    includePt: true,
  })) as { pt: { slides: { elements: { elementId: string; height: number }[] }[] } };
  const height = (id: string) => sizes.pt.slides[0]!.elements.find((el) => el.elementId === id)!.height;
  assert.equal(height("theme-text"), height("mono-text"));
  assert.ok(height("mono-text") > height("sans-text"));
  await assert.rejects(() => call("create_document", { path: "slides/報告書.ptica" }));
  await assert.rejects(() => call("create_document", { path: "../outside.ptica" }));
  // A .ptica.json document reads its file again when it changes on disk, such as a save from a text editor.
  const unopened = new ScenarioDocument(api, uriC);
  const onDisk = decodeProject(unopened.getText());
  onDisk.slides[0]!.notes = "Saved in a text editor";
  const reloads = unopened.reloads;
  await vscode.workspace.fs.writeFile(uriC, new TextEncoder().encode(encodeProject(onDisk)));
  await unopened.reloaded(reloads);
  assert.deepEqual(decodeProject(unopened.getText()), onDisk);
  assert.equal(unopened.isDirty, false);
  // The text of a change can arrive before its images, as in a checkout. The document reads the file again when they
  // arrive.
  const png = sampleImages.gradient!;
  const latePath = `assets/${createHash("sha256").update(png).digest("hex")}.bin`;
  const withImage = structuredClone(onDisk);
  withImage.assets.push({ id: "late", kind: "image", uri: "asset:late", mimeType: "image/png", pixelWidth: 64, pixelHeight: 64 });
  withImage.slides[0]!.elements.push(createImage("late-image", "late", createFrame(0, 0, 1000000, 1000000)));
  const beforeText = unopened.reloads;
  await vscode.workspace.fs.writeFile(uriC, new TextEncoder().encode(encodeProject(withImage, { late: latePath })));
  await unopened.reloaded(beforeText);
  assert.deepEqual(decodeProject(unopened.getText()), onDisk, "A file whose images have not arrived leaves the open version");
  const beforeImages = unopened.reloads;
  await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(uriC, "..", latePath), png);
  await unopened.reloaded(beforeImages);
  assert.deepEqual(decodeProject(unopened.getText()), withImage, "The document reads its file when the images arrive");
  assert.equal(unopened.isDirty, false);
  // A document opened without a folder of images reads the images of a change once the folder and the images arrive,
  // also after the reads of the text before them failed.
  const bare = vscode.Uri.joinPath(root, "bare", "bare.ptica.json");
  await vscode.workspace.fs.writeFile(bare, new TextEncoder().encode(encodeProject(onDisk)));
  await vscode.commands.executeCommand("vscode.openWith", bare, "ptica.editor");
  const bareDocument = new ScenarioDocument(api, bare);
  const bareReads = bareDocument.reloads;
  await vscode.workspace.fs.writeFile(bare, new TextEncoder().encode(encodeProject(withImage, { late: latePath })));
  await bareDocument.reloaded(bareReads);
  await new Promise((resolve) => setTimeout(resolve, 1500));
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(bare, "..", "assets"));
  await new Promise((resolve) => setTimeout(resolve, 500));
  await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(bare, "..", latePath), png);
  for (let i = 0; i < 60 && decodeProject(bareDocument.getText()).assets.length !== withImage.assets.length; i++)
    await new Promise((resolve) => setTimeout(resolve, 100));
  assert.deepEqual(decodeProject(bareDocument.getText()), withImage, "the document reads the images in a new folder of images");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  // The merge editor edits the file as its result, which VS Code would save with the slides, so the save stops.
  const merged = vscode.Uri.joinPath(root, "merge", "merged.ptica.json");
  const mergedText = new TextEncoder().encode(encodeProject(onDisk));
  await vscode.workspace.fs.writeFile(merged, mergedText);
  const [base, ours, theirs] = ["base", "ours", "theirs"].map((name) => vscode.Uri.joinPath(root, "merge", `${name}.json`));
  for (const side of [base!, ours!, theirs!]) await vscode.workspace.fs.writeFile(side, mergedText);
  await vscode.commands.executeCommand("vscode.openWith", merged, "ptica.editor");
  const mergedDocument = new ScenarioDocument(api, merged);
  const unsaved = decodeProject(mergedDocument.getText());
  unsaved.slides[0]!.notes = "Unsaved beside the merge editor";
  mergedDocument.replace(encodeProject(unsaved));
  await vscode.commands.executeCommand("_open.mergeEditor", {
    base,
    input1: { uri: ours, title: "Ours" },
    input2: { uri: theirs, title: "Theirs" },
    output: merged,
  });
  const mergeTab = () =>
    vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find(({ input }) => (input as { result?: unknown } | undefined)?.result?.toString() === merged.toString());
  for (let i = 0; i < 100 && !mergeTab(); i++) await new Promise((resolve) => setTimeout(resolve, 50));
  assert.ok(mergeTab(), "the merge editor opens");
  await assert.rejects(() => api.viewRequest(merged, "save"), /also open in another editor/, "the save stops beside the merge editor");
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(merged)), mergedText, "the file stays as it is");
  assert.ok(mergedDocument.isDirty, "the slides stay unsaved");
  await vscode.window.tabGroups.close(mergeTab()!);
  await vscode.commands.executeCommand("vscode.openWith", merged, "ptica.editor");
  await vscode.commands.executeCommand("workbench.action.files.revert");
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  // Export Slide Document writes a .ptica archive, also when its target is the file of the .ptica.json document itself.
  const own = vscode.Uri.joinPath(root, "merge", "own.ptica.json");
  const ownText = new TextEncoder().encode(encodeProject(onDisk));
  await vscode.workspace.fs.writeFile(own, ownText);
  await vscode.commands.executeCommand("vscode.openWith", own, "ptica.editor");
  const ownErrors = api.errors().length;
  await vscode.commands.executeCommand("ptica.exportDocument", own);
  assert.match(
    api.errors().slice(ownErrors).join("\n"),
    /Export to a \.ptica file/,
    "an export to the document's own .ptica.json is refused",
  );
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(own)), ownText);
  await vscode.commands.executeCommand("workbench.action.closeAllEditors");
  // New documents are .ptica files. Existing .ptica.json documents open but are not created.
  const json = vscode.Uri.joinPath(root, "slides/新規.ptica.json");
  await assert.rejects(() => call("create_document", { path: "slides/新規.ptica.json" }), /ending in \.ptica\b/);
  // A command shows its error instead of throwing it.
  assert.equal(await vscode.commands.executeCommand("ptica.newDocument", { target: json }), undefined);
  await assert.rejects(() => Promise.resolve(vscode.workspace.fs.stat(json)));
  console.log("VSCode実機: 同じフォルダの複数文書を新規作成・列挙・開き、提案・承認・Undoを文書ごとに分離");
}

// Match VS Code URI encoding for each workspace path segment.
const encodedPath = (path: string) =>
  path
    .split("/")
    .map((segment) => encodeURIComponent(segment).replace(/[!'()*]/gu, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`))
    .join("/");

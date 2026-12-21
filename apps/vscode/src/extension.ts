import { randomBytes, randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import type { Deck as StoredDeck } from "@ptica/core";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, type Deck, type ImageAsset, OperationError } from "@ptica/extension-office/model";
import {
  callHostTool,
  DocumentSession,
  type HostDocument,
  type HostWorkspace,
  hostToolDefinitions,
  type ImportedImage,
  ToolError,
  textMeasurement,
  toolError,
} from "@ptica/host-tools";
import { type AcceptSelection, createDeckTools, proposalListInput, type ReviewChoice, reviewInput } from "@ptica/llm-tools";
import type { PreparedCustomDocument } from "@ptica/renderer";
import * as vscode from "vscode";
import { autoSaveDelay, DocumentAutoSave } from "./auto-save.ts";
import { startBridge } from "./bridge.ts";
import { documentExtensions, documentSdk } from "./extensions.ts";
import { readWorkspaceImage } from "./image-source.ts";
import { ImageTransfer } from "./image-transfer.ts";
import { documents, type OpenDocument } from "./open-documents.ts";
import { acceptWithImages, type Decision, decisionOutcome, ProposalDecisions } from "./proposal-decisions.ts";
import {
  type HostArgs,
  type HostCall,
  type HostMethod,
  type HostResult,
  hostCall,
  hostReceives,
  replyError,
  type Snapshot,
  type ToView,
  type ViewArgs,
  type ViewCall,
  type ViewMethod,
  type ViewResult,
  viewResult,
} from "./protocol.ts";
import { setupAI, setupNotice } from "./setup.ts";
import { collectErrors, showError } from "./show-error.ts";
import { checkFileSize, type DocumentData, encodeArchive, type SlideDocument } from "./slide-document.ts";
import { registerSlideEditor, reloadCount, SLIDE_EDITOR, saveThroughVsCode } from "./slide-editor.ts";
import { createProjectDocument, documentPath } from "./workspace-documents.ts";

const PTICA_GLOB = "[pP][tT][iI][cC][aA]";
let requestId = 0;
// 提案IDは開いている全文書で1つの連番にする。AIが文書を取り違えても、別の文書の提案を指さない。
let proposalSequence = 0;
const nextProposalId = () => `p${++proposalSequence}`;
/** What the extension returns only to its integration tests, which VS Code runs in the test mode of extensions. */
export interface PticaTestApi {
  /**
   * The current version of an open document as the JSON text of its stored form, whether it is unsaved, and how many
   * times the extension has finished reading its file again after a change on disk.
   */
  document(uri: vscode.Uri): { text: string; dirty: boolean; reloads: number } | undefined;
  /** Replace the content of an open document with one edit that undo reverses. Its images must be in the document already. */
  replaceDocument(uri: vscode.Uri, deck: Deck): void;
  /** The error messages that the extension has shown. */
  errors(): string[];
  /** Send a request from the slide editor of an open document, as its view does. The request is checked as one from the view. */
  viewRequest(uri: vscode.Uri, method: string, args?: unknown): Promise<unknown>;
}

export async function activate(context: vscode.ExtensionContext): Promise<PticaTestApi | undefined> {
  const autoSaveOutput = vscode.window.createOutputChannel("Ptica autosave");
  context.subscriptions.push(
    autoSaveOutput,
    {
      dispose: () => {
        for (const model of documents.values()) model.autoSave?.dispose();
      },
    },
    vscode.workspace.onDidChangeConfiguration((event) => {
      for (const model of documents.values())
        if (event.affectsConfiguration("ptica", model.document.uri) || event.affectsConfiguration("files")) model.autoSave?.changed();
    }),
  );
  const reference = createDeckTools(new Editor(createEmptyDeck(), { extensions: documentExtensions() }));
  const workspace: HostWorkspace = {
    reference,
    async listDocuments() {
      // The editor opens names whose extension has other letter cases too, which globs match only by their letters.
      const files = await vscode.workspace.findFiles(`**/*.${PTICA_GLOB}`, "**/{node_modules,.git,.ptica}/**");
      const all = new Map(files.map((uri) => [uri.toString(), uri]));
      for (const model of documents.values()) all.set(model.document.uri.toString(), model.document.uri);
      return {
        workspaces: (vscode.workspace.workspaceFolders ?? []).map((folder) => ({
          name: folder.name,
          workspace: folder.uri.toString(),
        })),
        documents: [...all.values()]
          .sort((a, b) => a.toString().localeCompare(b.toString()))
          .map((uri) => {
            const model = documents.get(uri.toString());
            return {
              document: uri.toString(),
              path: vscode.workspace.asRelativePath(uri),
              open: Boolean(model?.panels.size),
              ...(model ? { version: model.session.editor.version, dirty: model.document.isDirty } : {}),
            };
          }),
      };
    },
    async createDocument(input) {
      const folders = vscode.workspace.workspaceFolders ?? [];
      const folder = input.workspace
        ? folders.find((f) => f.uri.toString() === input.workspace)
        : folders.length === 1
          ? folders[0]
          : undefined;
      if (folder?.uri.scheme !== "file") throw toolError("invalid-input", "Specify a workspace from list_documents.");
      const uri = vscode.Uri.file(await createProjectDocument(folder.uri.fsPath, input.path, input.template));
      const model = await openSlideDocument(uri);
      return { document: uri.toString(), version: model.session.editor.version };
    },
    async openDocument(document) {
      const uri = vscode.Uri.parse(document);
      const folder = vscode.workspace.getWorkspaceFolder(uri);
      if (!folder || uri.scheme !== "file") throw toolError("invalid-input", "Specify a document within the workspace.");
      await documentPath(folder.uri.fsPath, uri.fsPath);
      const model = await openSlideDocument(uri);
      return { document: uri.toString(), version: model.session.editor.version, dirty: model.document.isDirty };
    },
    async document(uri) {
      const model = documents.get(uri);
      if (!model) throw toolError("document-not-open", "Open the target document in the VS Code slide editor.");
      if (model.panels.size) await requestView(model, "flush", undefined);
      return documentHost(model);
    },
    proposalDocument(id) {
      for (const model of documents.values())
        if (model.session.tools.proposalStatus(id).status !== "unknown") return model.document.uri.toString();
      return undefined;
    },
  };
  let bridge: Promise<Awaited<ReturnType<typeof startBridge>>> | undefined;
  const ensureBridge = async () => {
    if (bridge) return bridge;
    if (!vscode.workspace.isTrusted) throw new Error("Configure AI integration in a trusted project.");
    const roots = (vscode.workspace.workspaceFolders ?? []).filter((f) => f.uri.scheme === "file").map((f) => f.uri.fsPath);
    if (!roots.length) throw new Error("Open a local or remote project.");
    bridge = startBridge(roots, {
      definitions: () => hostToolDefinitions(reference),
      call: (name, args) => callHostTool(workspace, name, args),
    }).catch((error) => {
      bridge = undefined;
      throw error;
    });
    await bridge;
  };
  const setupOutput = vscode.window.createOutputChannel("Ptica AI integration");
  const importOutput = vscode.window.createOutputChannel("Ptica PPTX import");
  context.subscriptions.push(setupOutput, importOutput);
  let settingAI = false;
  const installAI = async () => {
    if (settingAI) {
      void vscode.window.showInformationMessage("Updating AI integration settings. Wait for the completion notification.");
      return;
    }
    settingAI = true;
    try {
      const folder = vscode.workspace.workspaceFolders?.[0];
      if (folder?.uri.scheme !== "file") throw new Error("Open the project folder.");
      const result = await setupAI(
        folder.uri.fsPath,
        await readFile(vscode.Uri.joinPath(context.extensionUri, "dist/mcp.cjs").fsPath),
        await readFile(vscode.Uri.joinPath(context.extensionUri, "dist/SKILL.md").fsPath, "utf8"),
      );
      await ensureBridge();
      const notice = setupNotice(result);
      setupOutput.appendLine(`\nWorkspace: ${folder.uri.fsPath}\n${notice.details}`);
      const notification = notice.warning
        ? vscode.window.showWarningMessage(notice.message, "Show details")
        : vscode.window.showInformationMessage(notice.message, "Show details");
      void notification.then((action) => {
        if (action === "Show details") setupOutput.show(true);
      });
    } finally {
      settingAI = false;
    }
  };
  let bridgeFailure: string | undefined;
  const resolveEditor = async (model: OpenDocument, panel: vscode.WebviewPanel) => {
    // The slide editor works without AI integration. Each editor that opens tries again, and shows a reason once.
    if (vscode.workspace.isTrusted && vscode.workspace.workspaceFolders?.length)
      await ensureBridge().catch((error: unknown) => {
        const message = error instanceof Error ? error.message : String(error);
        if (message === bridgeFailure) return;
        bridgeFailure = message;
        void vscode.window.showWarningMessage(`Ptica AI integration is not available: ${message}`);
      });
    model.panels.add(panel);
    if (!model.autoSave) {
      model.autoSave = new DocumentAutoSave({
        delay: () => {
          const config = vscode.workspace.getConfiguration("ptica", model.document.uri);
          // The native afterDelay of a custom document uses the settings of no folder or language.
          const native = vscode.workspace.getConfiguration("files");
          return autoSaveDelay(config.get("autoSave"), config.get("autoSaveDelay"), native.get("autoSave"));
        },
        dirty: () => model.document.isDirty && model.panels.size > 0,
        prepare: async () => {
          for (const view of model.panels) if (!(await requestView(model, "auto_save_ready", undefined, view))) return false;
          return true;
        },
        save: () => saveThroughVsCode(model.document),
        error: (error) => {
          autoSaveOutput.appendLine(`${model.document.uri.toString()}: ${String(error)}`);
          void vscode.window
            .showWarningMessage("Ptica autosave failed. Unsaved changes are available. Try saving manually.", "Show details")
            .then((action) => {
              if (action) autoSaveOutput.show(true);
            });
        },
      });
      model.autoSave.changed();
    }
    let resolveReady!: () => void;
    const promise = new Promise<void>((resolve) => {
      resolveReady = resolve;
    });
    const ready = { promise, resolve: resolveReady };
    model.ready.set(panel, ready);
    model.transfers.set(panel, new ImageTransfer());
    const focusActiveCanvas = () => {
      if (model.panels.has(panel) && panel.active && panel.visible) void post(panel, { kind: "focus_canvas" });
    };
    panel.onDidChangeViewState(() => {
      if (panel.active && panel.visible) void ready.promise.then(focusActiveCanvas);
    });
    panel.webview.options = { enableScripts: true, localResourceRoots: [vscode.Uri.joinPath(context.extensionUri, "dist")] };
    const js = panel.webview.asWebviewUri(vscode.Uri.joinPath(context.extensionUri, "dist/webview.js"));
    // CSSOMを読める同一文書のスタイルにして、PNG出力時に適用された宣言だけを取得できるようにする。
    const css = await readFile(vscode.Uri.joinPath(context.extensionUri, "dist/editor.css").fsPath, "utf8");
    const nonce = randomBytes(16).toString("hex");
    const editorLayout = vscode.workspace.getConfiguration("ptica").get("editorLayout") === "canvas" ? "canvas" : "standard";
    panel.webview.html = `<!doctype html><html lang="ja"><head><meta charset="UTF-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src blob: data:; worker-src blob:; style-src ${panel.webview.cspSource} 'unsafe-inline'; script-src 'nonce-${nonce}';"><style>${css.replace(/<\/style/gi, "<\\/style")}</style></head><body data-layout="${editorLayout}"><div id="app" class="ptica-editor"></div><div id="error" role="alert"></div><script nonce="${nonce}" src="${js}"></script></body></html>`;
    panel.webview.onDidReceiveMessage(
      async (received: unknown) => {
        let message: ReturnType<typeof hostReceives>;
        try {
          message = hostReceives(received);
        } catch (error) {
          showError(error);
          return;
        }
        if (message.kind === "reply") {
          const p = model.requests.get(message.id);
          model.requests.delete(message.id);
          if (message.error !== undefined) p?.reject(message.code ? toolError(message.code, message.error) : new Error(message.error));
          else p?.resolve(message.value);
          return;
        }
        try {
          const request = hostCall(message);
          if (request.method !== "state") model.session.editor.extensions.assertCapabilities(message.extensions);
          const value = await dispatch(model, request, panel);
          if (model.panels.has(panel)) await post(panel, { kind: "reply", id: message.id, value });
          if (request.method === "ready") {
            ready.resolve();
            focusActiveCanvas();
          }
        } catch (error) {
          // The message only, without "Error:", which the view would show twice when it wraps the message again.
          if (model.panels.has(panel)) await post(panel, { kind: "reply", id: message.id, ...replyError(error) });
        }
      },
      undefined,
      context.subscriptions,
    );
    panel.onDidDispose(() => {
      model.panels.delete(panel);
      if (!model.panels.size) {
        model.autoSave?.dispose();
        delete model.autoSave;
      }
      ready.resolve();
      model.ready.delete(panel);
      for (const p of model.requests.values()) p.reject(toolError("editor-closed", "The editor view closed."));
      model.requests.clear();
    });
  };
  context.subscriptions.push(...registerSlideEditor({ createModel, resolveEditor, requestView, showVersion, postFileState }));
  const register = (name: string, run: (...args: unknown[]) => unknown) =>
    context.subscriptions.push(
      vscode.commands.registerCommand(`ptica.${name}`, async (...args: unknown[]) => {
        try {
          return await run(...args);
        } catch (error) {
          showError(error);
        }
      }),
    );
  register("open", async (value?: unknown) => {
    const uri = value instanceof vscode.Uri ? value : undefined;
    const file = uri ?? (await vscode.window.showOpenDialog({ filters: { "Ptica documents": ["ptica"] }, canSelectMany: false }))?.[0];
    if (file) await openSlideDocument(file);
  });
  register("setupAI", installAI);
  register("acceptProposal", async (id: unknown) => {
    if (typeof id !== "string") throw new Error("Supply a proposal ID.");
    const model = activeModel();
    // The webview button waits for its edit queue. Commands must also flush edits made before acceptance.
    if (model.panels.size && !model.decisions.accepting) await requestView(model, "flush", undefined);
    // A command has no review to show the reason in, so a refusal is an error here.
    const result = (await dispatch(model, { method: "accept", args: { id } })) as HostResult<"accept">;
    if (!result.ok) throw new Error(result.message ?? "Could not apply the proposal.");
    return result;
  });
  register("newDocument", async (value?: unknown) => {
    const folder = vscode.workspace.workspaceFolders?.[0];
    if (!folder) throw new Error("Open the project folder first.");
    const explicit =
      value && typeof value === "object" && "target" in value && value.target instanceof vscode.Uri ? value.target : undefined;
    let directory = vscode.Uri.joinPath(folder.uri, "slides");
    if (value instanceof vscode.Uri) {
      const stat = await vscode.workspace.fs.stat(value);
      directory = stat.type & vscode.FileType.Directory ? value : vscode.Uri.joinPath(value, "..");
    }
    const uri =
      explicit ??
      (await vscode.window.showSaveDialog({
        defaultUri: vscode.Uri.joinPath(directory, "untitled.ptica"),
        filters: { Ptica: ["ptica"] },
      }));
    if (!uri) return;
    const owner = vscode.workspace.getWorkspaceFolder(uri);
    if (!owner || uri.scheme !== "file") throw new Error("Create the file inside the workspace.");
    await createProjectDocument(owner.uri.fsPath, uri.fsPath);
    await openSlideDocument(uri);
    return uri;
  });
  register("createProject", async () => {
    const folder = vscode.workspace.workspaceFolders?.[0];
    if (!folder) throw new Error("Open the project folder first.");
    if (folder.uri.scheme !== "file") throw new Error("Open a local or remote project.");
    const uri = vscode.Uri.file(await createProjectDocument(folder.uri.fsPath, "slides/presentation.ptica"));
    await installAI();
    await openSlideDocument(uri);
  });
  register("exportPptx", async (target) => exportFile(activeModel(), "pptx", target instanceof vscode.Uri ? target : undefined));
  register("exportWith", async (value, output) => {
    const id =
      typeof value === "string"
        ? value
        : (
            await vscode.window.showQuickPick(
              [{ label: "PowerPoint", id: "pptx" }, ...documentSdk().exporters.map(({ label, id }) => ({ label, id }))],
              { placeHolder: "Select an output format" },
            )
          )?.id;
    if (!id) return;
    const model = activeModel();
    if (id === "pptx") return exportFile(model, "pptx", output instanceof vscode.Uri ? output : undefined);
    if (model.panels.size) await requestView(model, "flush", undefined);
    const { sdk } = model.session;
    if (!sdk.exporters.some((item) => item.id === id)) throw new Error(`Unknown output format: ${id}`);
    const target = output instanceof vscode.Uri ? output : await vscode.window.showSaveDialog({ filters: { JSON: ["json"] } });
    if (!target) return;
    const result = await sdk.exportAs(id, model.session.editor.deck);
    await vscode.workspace.fs.writeFile(target, result.data);
  });
  register("exportDocument", async (target) => exportFile(activeModel(), "ptica", target instanceof vscode.Uri ? target : undefined));
  register("importPptx", async (value?: unknown, output?: unknown) => {
    const source =
      value instanceof vscode.Uri
        ? value
        : (await vscode.window.showOpenDialog({ filters: { PowerPoint: ["pptx"] }, canSelectMany: false }))?.[0];
    if (!source) return;
    if ((await vscode.workspace.fs.stat(source)).size > 100 * 1024 * 1024) throw new Error("Files must be at most 100 MiB.");
    const result = await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: "Importing PPTX" }, async () =>
      documentSdk().importPptx(await vscode.workspace.fs.readFile(source)),
    );
    const target =
      output instanceof vscode.Uri
        ? output
        : await vscode.window.showSaveDialog({
            defaultUri: vscode.Uri.joinPath(
              source,
              "..",
              `${source.path
                .split("/")
                .at(-1)!
                .replace(/\.pptx$/i, "")}.ptica`,
            ),
            filters: { Ptica: ["ptica"] },
          });
    if (!target) return;
    // An open document would keep its version, and the row heights below would be measured for it.
    if (documents.has(target.toString()))
      throw new Error(`${target.path.split("/").pop()} is open in the slide editor. Close it, or import into another file.`);
    await vscode.workspace.fs.writeFile(target, encodeArchive(result));
    const model = await openSlideDocument(target);
    const baseVersion = model.session.editor.version;
    const operations = await requestView(model, "prepare_imported_tables", model.session.editor.deck);
    if (operations.length) {
      await model.session.apply(operations, baseVersion);
      broadcast(model);
      // Through VS Code, so that its save point follows.
      if (!(await saveThroughVsCode(model.document))) throw new Error("Could not save the imported table row heights.");
    }
    if (!result.diagnostics.length) {
      void vscode.window.showInformationMessage(`Imported ${result.deck.slides.length} slides.`);
      return;
    }
    importOutput.clear();
    importOutput.appendLine(`Some content in ${source.fsPath} could not be imported faithfully.`);
    for (const d of result.diagnostics)
      importOutput.appendLine(
        `- ${d.message} (${{ omitted: "omitted", approximated: "approximated", image: "image fallback", missing: "missing" }[d.action]}, ${d.count} occurrences)`,
      );
    const choice = await vscode.window.showWarningMessage(
      `Imported ${result.deck.slides.length} slides with ${result.diagnostics.length} types of fidelity issues.`,
      "Show details",
    );
    if (choice) importOutput.show(true);
  });
  context.subscriptions.push({
    dispose: () => {
      documents.clear();
      void bridge?.then((server) => server.close()).catch(showError);
    },
  });
  if (context.extensionMode !== vscode.ExtensionMode.Test) return undefined;
  const errors = collectErrors();
  return {
    errors,
    document(uri) {
      const model = documents.get(uri.toString());
      return (
        model && {
          text: JSON.stringify(model.session.editor.deck),
          dirty: model.document.isDirty,
          reloads: reloadCount(model.document),
        }
      );
    },
    async viewRequest(uri, method, args) {
      const model = documents.get(uri.toString());
      if (!model) throw new Error(`The document is not open: ${uri.toString()}`);
      return dispatch(model, hostCall({ method, args }), viewPanel(model));
    },
    replaceDocument(uri, deck) {
      const model = documents.get(uri.toString());
      if (!model) throw new Error(`The document is not open: ${uri.toString()}`);
      const baseVersion = model.session.editor.version;
      const operations = model.session.ingest(deck);
      if (!operations.length) return;
      model.document.edit(model.session.editor.deck, model.images);
      for (const panel of model.panels)
        void post(panel, {
          kind: "patch",
          patch: { baseVersion, version: model.session.editor.version, operations, images: model.transfers.get(panel)!.take(model.images) },
        });
    },
  };
}
/**
 * host-tools passes versions of the Editor's document, which are in the stored form, with the type of the drawing view of
 * the core.
 */
const stored = (deck: Parameters<HostDocument["layout"]>[0]) => deck as StoredDeck;
/** 開いている文書を、MCPの共通層から描画・計測・画像の取り込みができる形にする。描画と計測は表示中の編集画面へ依頼する。 */
function documentHost(model: OpenDocument): HostDocument {
  return {
    editor: model.session.editor,
    tools: model.session.tools,
    proposal: (id) => model.session.proposal(id),
    prepareProposal: (id) => model.session.prepareProposal(id, model.measure),
    async inspect(deck, slideId, version) {
      const panel = viewPanel(model);
      const state = { deck: stored(deck), version, images: model.transfers.get(panel)!.take({}) };
      return requestView(model, "inspect_slide", { state, slideId, width: 1280 }, panel);
    },
    async render(deck, slideId, version, width) {
      const panel = viewPanel(model);
      const state = { deck: stored(deck), version, images: model.transfers.get(panel)!.take(imagesFor(model, deck)) };
      return requestView(model, "render_slide", { state, slideId, width }, panel);
    },
    listFonts: (families) => requestView(model, "list_fonts", families ? { families } : {}),
    async layout(deck, command) {
      const result = await requestView(model, "layout", { deck: stored(deck), command }).catch((error: unknown) => {
        // The view could not lay out the command. The agent learns it as a refused edit, as for an invalid operation.
        throw error instanceof ToolError && error.body.code === "invalid-layout"
          ? new OperationError("invalid-layout", error.message)
          : error;
      });
      const staged: string[] = [];
      for (const [id, bytes] of Object.entries(result.images)) {
        model.stagedImages[id] = bytes;
        staged.push(id);
      }
      return { operations: result.operations, staged };
    },
    stageImage: (path, baseVersion) => stageWorkspaceImage(model, path, baseVersion),
    releaseImage: (id) => releaseStagedImage(model, id),
    async proposed(id, replaced) {
      for (const panel of model.panels) panel.reveal(undefined, true);
      await postReview(model, id, model.panels, replaced);
      // The list shows the proposal whether its review opens or it waits, so the views get both messages.
      postProposals(model);
    },
  };
}
function activeModel(): OpenDocument {
  const models = [...documents.values()];
  const model = models.find((m) => [...m.panels].some((p) => p.active)) ?? (models.length === 1 ? models[0] : undefined);
  if (!model) throw new Error("Open the slide document to edit.");
  return model;
}
async function openSlideDocument(uri: vscode.Uri): Promise<OpenDocument> {
  await vscode.commands.executeCommand("vscode.openWith", uri, SLIDE_EDITOR);
  const model = documents.get(uri.toString());
  if (!model) throw toolError("document-open-failed", "Could not open the slide document.");
  return model;
}
function createModel(document: SlideDocument): OpenDocument {
  let model: OpenDocument;
  const session = new DocumentSession(
    documentSdk(),
    document.data.deck,
    async (deck, { mergeKey }, isCurrent) => {
      if (!isCurrent()) return false;
      document.edit(deck, model.images, mergeKey);
      // An edit of the person can leave a pending proposal behind, which moves its card to 作り直しが必要 (L5).
      postPendingProposals(model);
      return true;
    },
    {
      acceptAsset: (asset) => isStagedImage(model, asset),
      proposalId: nextProposalId,
      // A proposal that the agent took back, or that closed with the one it built on, leaves the views' lists, and an
      // open review of it asks for its state again and says why it cannot be applied (B3).
      onProposalClosed: () => postProposals(model),
    },
  );
  model = {
    document,
    session,
    images: document.data.images,
    stagedImages: Object.create(null),
    panels: new Set(),
    ready: new Map(),
    transfers: new WeakMap(),
    requests: new Map(),
    decisions: new ProposalDecisions((id) => {
      for (const panel of model.panels) void post(panel, { kind: "accepting", id });
    }),
    measure: async (proposal) => {
      const measurement = textMeasurement(proposal);
      return measurement ? requestView(model, "measure", measurement) : [];
    },
  };
  return model;
}
/**
 * Draw the static images of custom elements, such as Vega-Lite charts, in the view, since the extension host has no DOM.
 * The images are made for each export and are not added to the document, so edits, undo and saving do not wait for them.
 * The export uses the given version of the document and its images, even if the document is edited while the view draws.
 */
async function drawInView(
  model: OpenDocument,
  deck: Deck,
  images: Readonly<Record<string, Uint8Array>>,
  ids: ReadonlySet<string>,
): Promise<PreparedCustomDocument> {
  if (!model.panels.size) throw new Error("Open the slide editor to export this document. The editor draws its charts as images.");
  const panel = viewPanel(model);
  // A chart can take seconds to draw, so the time limit grows with the number of charts.
  const response = await requestView(
    model,
    "prepare_custom",
    { deck, version: model.session.editor.version, images: model.transfers.get(panel)!.take(images), ids: [...ids] },
    panel,
    VIEW_TIMEOUT_MS * ids.size,
  );
  const prepared: Record<string, Uint8Array> = Object.assign(Object.create(null), images);
  for (const asset of response.deck.assets) {
    if (Object.hasOwn(prepared, asset.id)) continue;
    const bytes = response.images[asset.id];
    if (!bytes?.length || bytes.length > 32 * 1024 * 1024) throw new Error("Invalid static image data.");
    prepared[asset.id] = bytes;
  }
  return { deck: response.deck, images: prepared, diagnostics: response.diagnostics };
}
function imagesFor(model: OpenDocument, deck: Deck): Record<string, Uint8Array> {
  return Object.fromEntries(
    deck.assets.map((asset) => {
      const bytes = model.images[asset.id] ?? model.stagedImages[asset.id];
      if (!bytes) throw toolError("image-unavailable", `Image data not found: ${asset.id}`, { assetId: asset.id });
      return [asset.id, bytes];
    }),
  );
}

function pruneStagedImages(model: OpenDocument): void {
  const used = new Set(model.session.tools.pending().flatMap((p) => p.proposal.preview?.assets.map((a) => a.id) ?? []));
  for (const id of Object.keys(model.stagedImages)) if (!used.has(id)) releaseStagedImage(model, id);
}
/** ワークスペースの画像を読み、webviewで寸法を確かめて、承認まで文書の外に置く。 */
async function stageWorkspaceImage(model: OpenDocument, path: string, baseVersion: number): Promise<ImportedImage> {
  const folder = vscode.workspace.getWorkspaceFolder(model.document.uri);
  if (folder?.uri.scheme !== "file") throw toolError("invalid-image", "Specify an image inside the workspace.");
  const bytes = await readWorkspaceImage(folder.uri.fsPath, path);
  const assetId = `image-${randomUUID()}`;
  const panel = viewPanel(model);
  type Metadata = Pick<ImageAsset, "mimeType" | "pixelWidth" | "pixelHeight">;
  const { vector, png, ...metadata } = await requestView(
    model,
    "decode_image",
    { assetId, images: model.transfers.get(panel)!.take({ [assetId]: bytes }) },
    panel,
  ).catch((error) => {
    releaseStagedImage(model, assetId);
    // 画面側で読めない画像（形式・SVGの内容）は画像の誤りにする。応答の時間切れなどはその種類のまま返す。
    throw error instanceof ToolError ? error : toolError("invalid-image", error instanceof Error ? error.message : String(error));
  });
  if (baseVersion !== model.session.editor.version) {
    releaseStagedImage(model, assetId);
    throw toolError("stale-base", "The document changed while reading images. Read it again with read_deck.", {
      version: model.session.editor.version,
    });
  }
  model.stagedImages[assetId] = bytes;
  const asset = (id: string, info: Metadata): ImageAsset => ({ id, kind: "image", uri: `asset:${id}`, ...info });
  if (!vector || !png) return { raster: asset(assetId, metadata) };
  const rasterId = `image-${randomUUID()}`;
  model.stagedImages[rasterId] = png;
  return { raster: asset(rasterId, metadata), vector: asset(assetId, vector) };
}

/** ホストが読み込んで承認待ちに置いた画像か。LLMが書いただけの登録（uri・寸法のみ、data URL）は認めない。 */
function isStagedImage(model: OpenDocument, asset: ImageAsset): boolean {
  return Boolean(model.stagedImages[asset.id]) && asset.uri === `asset:${asset.id}`;
}

function releaseStagedImage(model: OpenDocument, id: string): void {
  delete model.stagedImages[id];
  if (model.images[id]) return;
  for (const panel of model.panels) {
    model.transfers.get(panel)!.forget(id);
    void post(panel, { kind: "release_image", id });
  }
}

function fileState(model: OpenDocument): { title: string; dirty: boolean } {
  return {
    title: model.document.uri.path
      .split("/")
      .pop()!
      .replace(/\.ptica$/i, ""),
    dirty: model.document.isDirty,
  };
}
/** Show a version that undo, redo or a read of the file restored. A version that the session rejects is not shown. */
function showVersion(model: OpenDocument, data: DocumentData): void {
  const baseVersion = model.session.editor.version;
  const operations = model.session.ingest(data.deck);
  model.images = data.images;
  if (!operations.length) {
    broadcast(model);
    return;
  }
  for (const panel of model.panels)
    void post(panel, {
      kind: "patch",
      patch: {
        baseVersion,
        version: model.session.editor.version,
        operations,
        images: model.transfers.get(panel)!.take(model.images),
      },
    });
  // A patch carries the document alone. An undo can return a proposal to the waiting ones (U8), so the lists follow.
  postPendingProposals(model);
}

/** Tells the views about the proposals after the document changed, which can move one between the sections. */
function postPendingProposals(model: OpenDocument): void {
  if (model.session.tools.pending().length) postProposals(model);
}
function postFileState(model: OpenDocument): void {
  for (const panel of model.panels) void post(panel, { kind: "file_state", ...fileState(model) });
}
function snapshot(model: OpenDocument, panel: vscode.WebviewPanel, resetImages = false): Snapshot {
  return {
    extensions: model.session.editor.extensions.capabilities(),
    ...fileState(model),
    deck: model.session.editor.deck,
    version: model.session.editor.version,
    images: model.transfers.get(panel)!.take(model.images, resetImages),
    accepting: model.decisions.accepting,
    proposals: proposalListInput(model.session.tools),
  };
}
/**
 * Sends a proposal to the views as the review screen needs it: the plain data of `reviewInput`, with every result
 * measured on the current version and the images they draw. `replaces` is the proposal it revises, which a view
 * replaces in its review and its list. A proposal that no longer applies comes with the reason and without results.
 */
async function postReview(
  model: OpenDocument,
  id: string,
  panels: Iterable<vscode.WebviewPanel> = model.panels,
  replaces?: string,
): Promise<void> {
  const input = reviewInput(model.session.tools, id);
  if (!input) throw model.session.proposalError(id);
  const choices = await Promise.all(input.choices.map((choice) => measuredChoice(model, choice)));
  const images: Record<string, Uint8Array> = {};
  for (const choice of choices) Object.assign(images, imagesFor(model, choice.after));
  const review = { ...input, choices };
  for (const panel of panels)
    void post(panel, {
      kind: "proposal",
      id,
      ...(replaces ? { replaces } : {}),
      label: input.title,
      version: model.session.editor.version,
      review,
      images: model.transfers.get(panel)!.take(images),
    });
}
/**
 * One result of a review with its text measured in the view, so that the review draws the tables as the accept will
 * write them. The accept measures the same selection again and shares this measurement.
 */
async function measuredChoice(model: OpenDocument, choice: ReviewChoice): Promise<ReviewChoice> {
  try {
    // The first alternative is the whole proposal, which needs no selection, so an accept of it shares this result.
    const measured = await model.session.prepareProposal(
      choice.proposalId,
      model.measure,
      choice.variant ? { variant: choice.variant } : undefined,
    );
    return measured.preview ? { ...choice, after: measured.preview, changes: measured.changes } : choice;
  } catch {
    // The measurement failed, such as when the view closed. The result is still shown, with its unmeasured layout.
    return choice;
  }
}
/** Tells the views about every proposal, so that their lists, their notices and their open reviews follow. */
function postProposals(model: OpenDocument): void {
  const proposals = proposalListInput(model.session.tools);
  for (const panel of model.panels) void post(panel, { kind: "proposals", proposals });
}
function broadcast(model: OpenDocument): void {
  for (const panel of model.panels) void post(panel, { kind: "state", state: snapshot(model, panel) });
}
function viewPanel(model: OpenDocument): vscode.WebviewPanel {
  const panel = [...model.panels].find((panel) => panel.visible) ?? [...model.panels][0];
  if (!panel) throw toolError("editor-not-open", "Open the slide editor for measurement using open_document.");
  return panel;
}
const VIEW_TIMEOUT_MS = 10000;
function post(panel: vscode.WebviewPanel, message: ToView): Thenable<boolean> {
  return panel.webview.postMessage(message);
}
function requestView<M extends ViewMethod>(
  model: OpenDocument,
  method: M,
  args: ViewArgs<M>,
  panel = viewPanel(model),
  timeoutMs = VIEW_TIMEOUT_MS,
): Promise<ViewResult<M>> {
  const id = ++requestId;
  // TypeScript does not relate the arguments of a generic method to the method, so the call takes its type here.
  const call = { method, args } as ViewCall;
  return new Promise((resolve, reject) => {
    const timeout = setTimeout(() => {
      model.requests.delete(id);
      reject(toolError("editor-timeout", `The editor did not respond to ${method}. Wait briefly and retry.`));
    }, timeoutMs);
    model.requests.set(id, {
      resolve: (value) => {
        clearTimeout(timeout);
        try {
          resolve(viewResult(method, value));
        } catch (error) {
          reject(error);
        }
      },
      reject: (error) => {
        clearTimeout(timeout);
        reject(error);
      },
    });
    const failed = (error: Error) => {
      model.requests.get(id)?.reject(error);
      model.requests.delete(id);
    };
    void (model.ready.get(panel)?.promise ?? Promise.resolve())
      .then(() => (model.requests.has(id) ? post(panel, { kind: "request", id, ...call }) : false))
      .then(
        (sent) => {
          if (!sent) failed(new Error(`Cannot send the request to the editor (${method}).`));
        },
        (error) => failed(new Error(String(error))),
      );
  });
}
/** The requests of the view that change the document. They fail while a proposal is accepted. */
const EDITS: ReadonlySet<HostMethod> = new Set(["transact", "undo", "redo", "rename"]);
async function dispatch(model: OpenDocument, request: HostCall, panel?: vscode.WebviewPanel): Promise<unknown> {
  if (EDITS.has(request.method)) model.decisions.assertEditable();
  // TypeScript does not relate the arguments in the union of requests to the handler of their method.
  const handle = hostHandlers[request.method] as (model: OpenDocument, args: unknown, panel?: vscode.WebviewPanel) => Promise<unknown>;
  return handle(model, request.args, panel);
}
/** The handler of each request of the view, by its method. */
const hostHandlers: {
  [M in HostMethod]: (model: OpenDocument, args: HostArgs<M>, panel?: vscode.WebviewPanel) => Promise<HostResult<M>>;
} = {
  ready: async () => true,
  showProposal: async (model, { id }, panel) => {
    // A revision may have replaced the proposal between the view asking for it and this answer. The view then sees the
    // revision, marked as one, instead of an error it cannot act on (R12). An accept still names the ID of the version
    // the person reviewed (D10).
    const latest = model.session.tools.latestProposal(id);
    await postReview(model, latest, panel ? [panel] : model.panels, latest === id ? undefined : id);
    return true;
  },
  state: async (model, _, panel) => snapshot(model, panel ?? viewPanel(model), true),
  transact: async (model, input) => {
    if (input.baseVersion !== model.session.editor.version) throw new Error("The document changed.");
    const proposal = model.session.editor.propose({ baseVersion: input.baseVersion, operations: input.operations, origin: "user" });
    if (!proposal.preview) throw new Error("Invalid operation.");
    for (const [id, data] of Object.entries(input.images)) {
      if (!proposal.preview.assets.some((asset) => asset.id === id)) throw new Error("The document does not contain this image.");
      if (model.images[id] && !Buffer.from(model.images[id]).equals(data)) throw new Error("An image with this ID already exists.");
    }
    // Typing that the view sends in several calls makes one step of undo, as in the view's own editor.
    const mergeKey = input.mergeKey ? { mergeKey: input.mergeKey } : {};
    try {
      await acceptWithImages(model, input.images, () => model.session.apply(input.operations, input.baseVersion, mergeKey));
    } catch (error) {
      if (error instanceof ToolError && error.body.code === "resync-required") showVersion(model, model.document.data);
      throw error;
    }
    return { version: model.session.editor.version };
  },
  undo: async () => {
    await vscode.commands.executeCommand("undo");
    return true;
  },
  redo: async () => {
    await vscode.commands.executeCommand("redo");
    return true;
  },
  download: async (model, { data, name }) => {
    if (!["template.ptica", "template-set.ptica", "slide.png", "slides.pdf"].includes(name) || data.length > 100 * 1024 * 1024)
      throw new Error("Invalid output data.");
    const target = await vscode.window.showSaveDialog({ defaultUri: vscode.Uri.joinPath(model.document.uri, "..", name) });
    if (target) await vscode.workspace.fs.writeFile(target, data);
    return Boolean(target);
  },
  rename: async (model, { name }) => {
    if (
      !name.trim() ||
      name !== name.trim() ||
      /[\\/:*?"<>|]/.test(name) ||
      /[. ]$/.test(name) ||
      [...name].some((char) => char.charCodeAt(0) < 32)
    )
      throw new Error("Enter a valid filename.");
    const source = model.document.uri;
    const suffix = source.path.match(/\.ptica$/i)?.[0];
    if (!suffix || source.scheme === "untitled") throw new Error("Save the document before renaming it.");
    const target = vscode.Uri.joinPath(source, "..", `${name}${suffix}`);
    if (target.toString() === source.toString()) return name;
    try {
      await vscode.workspace.fs.stat(target);
      throw new Error("A file with this name already exists.");
    } catch (error) {
      if (!(error instanceof vscode.FileSystemError && error.code === "FileNotFound")) throw error;
    }
    const edit = new vscode.WorkspaceEdit();
    edit.renameFile(source, target, { overwrite: false, ignoreIfExists: false });
    if (!(await vscode.workspace.applyEdit(edit))) throw new Error("Could not rename the file. Check the filename and permissions.");
    return name;
  },
  // By its URI, since another editor may be active by the time the view's edits have arrived.
  save: (model) => saveThroughVsCode(model.document),
  loadDocumentSource: async (model) => {
    const [uri] =
      (await vscode.window.showOpenDialog({
        title: "Select a presentation to import",
        canSelectMany: false,
        filters: { Ptica: ["ptica"] },
      })) ?? [];
    if (!uri) return null;
    if (!uri.path.toLowerCase().endsWith(".ptica")) throw new Error("Select a .ptica file.");
    checkFileSize((await vscode.workspace.fs.stat(uri)).size);
    // The editor of the view checks the document when it takes slides from it.
    const { deck, images } = model.session.sdk.loadDocument(await vscode.workspace.fs.readFile(uri), { validate: false });
    return { deck, images };
  },
  newDocument: async () => {
    await vscode.commands.executeCommand("ptica.newDocument");
    return true;
  },
  importPptx: async () => {
    await vscode.commands.executeCommand("ptica.importPptx");
    return true;
  },
  open: async () => {
    await vscode.commands.executeCommand("ptica.open");
    return true;
  },
  exportPptx: async (model) => {
    await exportFile(model, "pptx");
    return true;
  },
  accept: (model, request) => decide(model, request.id, "accept", () => acceptProposal(model, request)),
  reject: async (model, { ids, comment }) => {
    // A group of overlapping proposals goes back together. The first refusal is the reason the review shows.
    let result: HostResult<"reject"> = { ok: true };
    for (const id of ids) {
      result = await decide(model, id, "reject", () => rejectProposal(model, id, comment));
      if (!result.ok) return result;
    }
    return result;
  },
};
/**
 * Applies or sends back a proposal for the user. Overlapping requests for one proposal, such as repeated clicks, share
 * one. A refusal the user can act on comes back as the result, so that the review says why and stays open.
 */
async function decide(model: OpenDocument, id: string, method: Decision, run: () => Promise<void>): Promise<HostResult<"accept">> {
  try {
    await model.decisions.run(id, method, run);
    return { ok: true };
  } catch (error) {
    // A revision that arrived before the click replaced this proposal, so the review shows the revision instead (D10).
    const revised = model.session.tools.proposalStatus(id).status === "replaced";
    return { ok: false, ...(revised ? { revised: true } : {}), message: error instanceof Error ? error.message : String(error) };
  }
}
/**
 * 利用者が画面で反映する。すでに反映済みの提案は、誤りにせずそのまま終える（利用者の意図は満たされている）。
 * 使えない提案の理由は、AI向けの文言（read_deckで読み直す等）ではなく利用者向けの文言で返す。
 */
async function acceptProposal(model: OpenDocument, { id, reviewedVersion, variant, units, comment }: HostArgs<"accept">): Promise<void> {
  const outcome = decisionOutcome(model.session.tools.proposalStatus(id).status, "accept");
  if (outcome === "done") return;
  if (outcome !== "proceed") throw new Error(outcome.message);
  if (reviewedVersion !== undefined && reviewedVersion !== model.session.editor.version)
    throw new Error("The document changed. Review the updated proposal before applying it.");
  const selection: AcceptSelection | undefined =
    variant || units || comment
      ? { ...(variant ? { variant } : {}), ...(units ? { units } : {}), ...(comment ? { comment } : {}) }
      : undefined;
  // Measurement adjusts layout only. The images are those of what the user chose, which a partial accept writes.
  const chosen = await model.session.prepareProposal(id, undefined, selection);
  if (!chosen.preview) throw model.session.proposalError(id);
  try {
    await acceptWithImages(model, imagesFor(model, chosen.preview), () => model.session.accept(id, model.measure, selection));
  } catch (error) {
    if (!(error instanceof ToolError && error.body.code === "resync-required")) throw error;
    showVersion(model, model.document.data);
    if (model.session.tools.proposalStatus(id).status !== "accepted") throw error;
  }
  pruneStagedImages(model);
  broadcast(model);
}
/** 利用者が画面で差し戻す。コメントはAIが次の提案で読む。すでに差し戻した提案はそのまま終える。 */
async function rejectProposal(model: OpenDocument, id: string, comment?: string): Promise<void> {
  const outcome = decisionOutcome(model.session.tools.proposalStatus(id).status, "reject");
  if (outcome === "done") return;
  if (outcome !== "proceed") throw new Error(outcome.message);
  model.session.tools.reject(id, comment === undefined ? {} : { comment });
  pruneStagedImages(model);
  broadcast(model);
}
async function exportFile(model: OpenDocument, kind: "pptx" | "ptica", output?: vscode.Uri): Promise<void> {
  if (model.panels.size) await requestView(model, "flush", undefined);
  const target =
    output ??
    (await vscode.window.showSaveDialog({
      defaultUri: vscode.Uri.joinPath(
        model.document.uri,
        "..",
        `${model.document.uri.path
          .split("/")
          .at(-1)!
          .replace(/\.ptica$/i, "")}.${kind}`,
      ),
      filters: { [kind]: [kind] },
    }));
  if (!target) return;
  if (kind === "ptica" && target.toString() === model.document.uri.toString()) {
    if (!(await saveThroughVsCode(model.document))) throw new Error("Could not save the document.");
    return;
  }
  let result: { data: Uint8Array; diagnostics: readonly unknown[] };
  if (kind === "pptx") {
    // Export the current version. Edits made while the view draws the charts belong to the next export.
    const images: Record<string, Uint8Array> = Object.assign(Object.create(null), model.images);
    result = await model.session.sdk.exportPptx(model.session.editor.deck, images, {
      drawStaticImages: (deck, images, ids) => drawInView(model, deck, images, ids),
    });
  } else {
    result = { data: encodeArchive({ deck: model.session.editor.deck, images: model.images }), diagnostics: [] };
  }
  await vscode.workspace.fs.writeFile(target, result.data);
  void vscode.window.showInformationMessage(`Exported ${kind} with ${result.diagnostics.length} diagnostics.`);
}

import { createHash, randomBytes, randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { kpiJsonExporter } from "@ptica/example-kpi";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  customAssetOperations,
  customElements,
  customFallbackImage,
  type Deck,
  Editor,
  type ImageAsset,
  type Operation,
  OperationError,
  type Proposal,
  validateDeck,
} from "@ptica/extension-office/model";
import { ExporterRegistry, exportPptx, importPptx } from "@ptica/extension-office/pptx";
import { VEGA_LITE_ID, VEGA_LITE_RENDER_REVISION } from "@ptica/extension-vega-lite";
import { createDeckTools } from "@ptica/llm-tools";
import * as vscode from "vscode";
import { ArchiveDocument, type ArchiveHistory } from "./archive-document.ts";
import { autoSaveDelay, DocumentAutoSave } from "./auto-save.ts";
import { startBridge } from "./bridge.ts";
import { loadDocumentSource } from "./document-source.ts";
import { documentExtensions, needsCustomSnapshot, storeDocument } from "./extensions.ts";
import { callHostTool, type HostDocument, type HostWorkspace, hostToolDefinitions } from "./host-tools.ts";
import type { ImportedImage } from "./image-paths.ts";
import { readWorkspaceImage } from "./image-source.ts";
import { ImageTransfer } from "./image-transfer.ts";
import { assetFile, decodeProject, encodeProject, projectImages, projectTextChange } from "./project.ts";
import { decisionOutcome, ProposalDecisions } from "./proposal-decisions.ts";
import type { Reply, Request, Snapshot } from "./protocol.ts";
import { DocumentSession } from "./session.ts";
import { setupAI, setupNotice } from "./setup.ts";
import { ToolError, toolError } from "./tool-error.ts";
import { textMeasurement } from "./view-data.ts";
import { createProjectDocument, documentPath } from "./workspace-documents.ts";

interface OpenDocument {
  autoSave?: DocumentAutoSave;
  restoringHistory?: boolean;
  document: vscode.TextDocument | ArchiveDocument;
  session: DocumentSession;
  images: Record<string, Uint8Array>;
  stagedImages: Record<string, Uint8Array>;
  imageFiles: Record<string, string>;
  writingText?: string;
  writtenVersion?: number;
  panels: Set<vscode.WebviewPanel>;
  ready: Map<vscode.WebviewPanel, { promise: Promise<void>; resolve(): void }>;
  transfers: WeakMap<vscode.WebviewPanel, ImageTransfer>;
  requests: Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>;
  /** 処理中の反映・破棄。同じ提案への重なった依頼（ボタンの連続クリックなど）をまとめる。 */
  decisions: ProposalDecisions;
  measure: (proposal: Proposal) => Promise<Operation[]>;
  verified?: { documentVersion: number; editorVersion: number };
}
const documents = new Map<string, OpenDocument>();
const archiveRenames = new Map<string, { history: ArchiveHistory; source: vscode.Uri }>();
const loadingDocuments = new Map<string, Promise<OpenDocument>>();
let requestId = 0;
// 提案IDは開いている全文書で1つの連番にする。AIが文書を取り違えても、別の文書の提案を指さない。
let proposalSequence = 0;
const nextProposalId = () => `p${++proposalSequence}`;
export async function activate(context: vscode.ExtensionContext): Promise<void> {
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
        if (
          event.affectsConfiguration("ptica", model.document.uri) ||
          event.affectsConfiguration("files", model.document instanceof ArchiveDocument ? undefined : model.document)
        )
          model.autoSave?.changed();
    }),
  );
  const reference = createDeckTools(new Editor(createEmptyDeck(), { extensions: documentExtensions() }));
  const workspace: HostWorkspace = {
    reference,
    async listDocuments() {
      const files = await vscode.workspace.findFiles("**/*.{ptica,ptica.json}", "**/{node_modules,.git,.ptica}/**");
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
      if (model.panels.size) await requestView(model, "flush");
      await assertReady(model);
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
  const resolveEditor = async (model: OpenDocument, panel: vscode.WebviewPanel) => {
    if (vscode.workspace.isTrusted && vscode.workspace.workspaceFolders?.length) await ensureBridge();
    model.panels.add(panel);
    if (!model.autoSave) {
      model.autoSave = new DocumentAutoSave({
        delay: () => {
          const config = vscode.workspace.getConfiguration("ptica", model.document.uri);
          // バイナリの標準afterDelayは、フォルダや言語に属さない内部URIの設定を使う。
          const native = vscode.workspace.getConfiguration("files", model.document instanceof ArchiveDocument ? undefined : model.document);
          return autoSaveDelay(config.get("autoSave"), config.get("autoSaveDelay"), native.get("autoSave"));
        },
        dirty: () => !model.restoringHistory && model.document.isDirty && model.panels.size > 0,
        prepare: async () => {
          for (const view of model.panels) if (!(await requestView(model, "auto_save_ready", undefined, view))) return false;
          return true;
        },
        save: async () => Boolean(await vscode.workspace.save(model.document.uri)),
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
      if (model.panels.has(panel) && panel.active && panel.visible) void panel.webview.postMessage({ kind: "focus_canvas" });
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
      async (message: Request | Reply) => {
        if (message.kind === "reply") {
          const p = model.requests.get(message.id);
          model.requests.delete(message.id);
          if (message.error) p?.reject(new Error(message.error));
          else p?.resolve(message.value);
          return;
        }
        if (message.kind !== "request") return;
        try {
          if (message.method !== "state") model.session.editor.extensions.assertCapabilities(message.extensions);
          const value = await dispatch(model, message.method, message.args, panel);
          if (model.panels.has(panel)) await panel.webview.postMessage({ kind: "reply", id: message.id, value });
          if (message.method === "ready") {
            ready.resolve();
            focusActiveCanvas();
          }
        } catch (error) {
          // 画面には文言だけを送る。「Error:」を付けると、画面で包み直したときに重なって表示される。
          if (model.panels.has(panel))
            await panel.webview.postMessage({
              kind: "reply",
              id: message.id,
              error: error instanceof Error ? error.message : String(error),
            });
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
  const provider: vscode.CustomTextEditorProvider = {
    resolveCustomTextEditor: async (document, panel) => resolveEditor(await getDocument(document), panel),
  };
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider("ptica.editor", provider, {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: false,
    }),
  );
  const restoringArchives = new Map<ArchiveDocument, ArchiveHistory>();
  const restoringSavePoint = new Set<ArchiveDocument>();
  context.subscriptions.push(
    vscode.workspace.onWillRenameFiles((event) => {
      event.waitUntil(
        (async () => {
          for (const { oldUri, newUri } of event.files) {
            const model = documents.get(oldUri.toString());
            if (!(model?.document instanceof ArchiveDocument)) continue;
            if (model.panels.size) await requestView(model, "flush");
            try {
              await vscode.workspace.fs.stat(newUri);
              continue;
            } catch (error) {
              if (!(error instanceof vscode.FileSystemError && error.code === "FileNotFound")) throw error;
            }
            archiveRenames.set(newUri.toString(), { history: model.document.captureHistory(), source: oldUri });
          }
        })(),
      );
    }),
  );
  const archiveEdits = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<ArchiveDocument>>();
  const archiveProvider: vscode.CustomEditorProvider<ArchiveDocument> = {
    onDidChangeCustomDocument: archiveEdits.event,
    openCustomDocument: async (uri, openContext) => {
      const read = async (path: vscode.Uri) => {
        if ((await vscode.workspace.fs.stat(path)).size > 100 * 1024 * 1024) throw new Error("Document files must be at most 100 MiB.");
        return vscode.workspace.fs.readFile(path);
      };
      const document = new ArchiveDocument(
        uri,
        await read(uri),
        {
          read,
          write: async (path, bytes) => {
            await vscode.workspace.fs.writeFile(path, bytes);
          },
          remove: async (path) => {
            await vscode.workspace.fs.delete(path);
          },
        },
        openContext.backupId ? await read(vscode.Uri.parse(openContext.backupId)) : undefined,
      );
      let transferred = archiveRenames.get(uri.toString());
      archiveRenames.delete(uri.toString());
      if (transferred) {
        try {
          await vscode.workspace.fs.stat(transferred.source);
          transferred = undefined;
        } catch (error) {
          if (!(error instanceof vscode.FileSystemError && error.code === "FileNotFound")) throw error;
        }
      }
      if (transferred) {
        document.restoreHistory(transferred.history);
        restoringArchives.set(document, transferred.history);
      }
      const model = createArchiveModel(document);
      model.restoringHistory = Boolean(transferred);
      document.onEdit = (edit) => {
        archiveEdits.fire({ document, ...edit });
        postFileState(model);
        model.autoSave?.changed();
      };
      document.onRestore = (data) => {
        postFileState(model);
        model.autoSave?.changed();
        const baseVersion = model.session.editor.version;
        const operations = model.session.ingest(data.deck);
        model.images = data.images;
        if (!operations.length) {
          broadcast(model);
          return;
        }
        for (const panel of model.panels)
          void panel.webview.postMessage({
            kind: "patch",
            patch: {
              baseVersion,
              version: model.session.editor.version,
              operations,
              images: model.transfers.get(panel)!.take(model.images),
            },
          });
      };
      document.onDispose = () => {
        model.autoSave?.dispose();
        if (documents.get(uri.toString()) === model) documents.delete(uri.toString());
      };
      documents.set(uri.toString(), model);
      return document;
    },
    resolveCustomEditor: async (document, panel) => {
      const model = documents.get(document.uri.toString())!;
      await resolveEditor(model, panel);
      const history = restoringArchives.get(document);
      if (!history) return;
      restoringArchives.delete(document);
      void (async () => {
        await model.ready.get(panel)!.promise;
        const savedIndex = history.states.indexOf(history.saved);
        // 保存位置をnative履歴にも戻す。この保存ではファイルを一切書き換えない。
        for (let index = history.states[0] === history.saved ? 1 : 0; index < history.states.length; index++) {
          archiveEdits.fire({ document, ...document.historyEdit(index) });
          if (index === savedIndex) {
            restoringSavePoint.add(document);
            try {
              await vscode.workspace.save(document.uri);
            } finally {
              restoringSavePoint.delete(document);
            }
          }
        }
        postFileState(model);
      })()
        .catch(showError)
        .finally(() => {
          model.restoringHistory = false;
          model.autoSave?.changed();
          postFileState(model);
        });
    },
    saveCustomDocument: async (document, token) => {
      if (restoringSavePoint.has(document)) return;
      const model = documents.get(document.uri.toString())!;
      if (model.panels.size) await requestView(model, "flush");
      await ensureCustomSnapshots(model);
      await document.save(token);
      postFileState(model);
    },
    saveCustomDocumentAs: async (document, target, token) => {
      const model = documents.get(document.uri.toString())!;
      if (model.panels.size) await requestView(model, "flush");
      await ensureCustomSnapshots(model);
      await document.saveAs(target, token);
    },
    revertCustomDocument: async (document) => {
      await document.revert();
      const model = documents.get(document.uri.toString());
      if (model) postFileState(model);
    },
    backupCustomDocument: async (document, backupContext, token) => {
      const model = documents.get(document.uri.toString())!;
      if (model.panels.size) await requestView(model, "flush");
      await ensureCustomSnapshots(model);
      return document.backup(backupContext.destination, token);
    },
  };
  context.subscriptions.push(
    archiveEdits,
    vscode.window.registerCustomEditorProvider("ptica.archive", archiveProvider, {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: false,
    }),
  );
  context.subscriptions.push(
    vscode.workspace.onDidChangeTextDocument((event) => {
      const model = documents.get(event.document.uri.toString());
      if (model) postFileState(model);
      if (!model || model.document instanceof ArchiveDocument || !event.contentChanges.length) return;
      model.autoSave?.changed();
      try {
        const text = event.document.getText();
        if (text === model.writingText) return;
        const files = projectImages(text);
        const deck = decodeProject(text);
        const before = model.session.editor.version;
        const operations = model.session.ingest(deck);
        const imagesChanged = JSON.stringify(files) !== JSON.stringify(model.imageFiles);
        for (const id of Object.keys(model.images)) if (files[id] !== model.imageFiles[id]) delete model.images[id];
        model.imageFiles = files;
        if (imagesChanged && before === model.session.editor.version) {
          void reloadImages(model)
            .then(() => broadcast(model))
            .catch(showError);
          return;
        }
        if (before !== model.session.editor.version)
          void reloadImages(model)
            .then(() => {
              // 別の更新が先行した場合は、最新の完全な状態を送って版を揃える。
              if (model.session.editor.version !== before + 1) {
                broadcast(model);
                return;
              }
              for (const panel of model.panels)
                void panel.webview.postMessage({
                  kind: "patch",
                  patch: {
                    baseVersion: before,
                    version: model.session.editor.version,
                    operations,
                    images: model.transfers.get(panel)!.take(model.images),
                  },
                });
            })
            .catch(showError);
      } catch (error) {
        void vscode.window.showErrorMessage(`Cannot display the document. Keeping the last valid view: ${String(error)}`);
      }
    }),
  );
  context.subscriptions.push(
    vscode.workspace.onWillSaveTextDocument((event) => {
      const model = documents.get(event.document.uri.toString());
      if (model?.panels.size && !(model.document instanceof ArchiveDocument))
        event.waitUntil(
          requestView(model, "flush")
            .then(() => ensureCustomSnapshots(model))
            .then(() => []),
        );
    }),
  );
  context.subscriptions.push(
    vscode.workspace.onDidCloseTextDocument((document) => {
      const model = documents.get(document.uri.toString());
      if (model && !(model.document instanceof ArchiveDocument) && !model.panels.size) documents.delete(document.uri.toString());
    }),
  );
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
    const file =
      uri ?? (await vscode.window.showOpenDialog({ filters: { "Ptica documents": ["ptica", "ptica.json"] }, canSelectMany: false }))?.[0];
    if (file) await openSlideDocument(file);
  });
  register("setupAI", installAI);
  register("acceptProposal", async (id: unknown) => {
    if (typeof id !== "string") throw new Error("Supply a proposal ID.");
    return dispatch(activeModel(), "accept", { id });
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
        filters: { "Ptica (embedded images)": ["ptica"], "Ptica JSON (external image files)": ["ptica.json"] },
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
    const uri = vscode.Uri.file(await createProjectDocument(folder.uri.fsPath, "slides/presentation.ptica.json"));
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
              [
                { label: "PowerPoint", id: "pptx" },
                { label: kpiJsonExporter.label, id: kpiJsonExporter.id },
              ],
              { placeHolder: "Select an output format" },
            )
          )?.id;
    if (!id) return;
    const model = activeModel();
    if (id === "pptx") return exportFile(model, "pptx", output instanceof vscode.Uri ? output : undefined);
    if (model.panels.size) await requestView(model, "flush");
    await assertReady(model);
    const registry = new ExporterRegistry([kpiJsonExporter]);
    if (!registry.list().some((item) => item.id === id)) throw new Error(`Unknown output format: ${id}`);
    const target = output instanceof vscode.Uri ? output : await vscode.window.showSaveDialog({ filters: { JSON: ["json"] } });
    if (!target) return;
    await assertReady(model);
    const result = await registry.export(id, model.session.editor.deck);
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
      importPptx(await vscode.workspace.fs.readFile(source)),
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
            filters: { "Ptica (embedded images)": ["ptica"] },
          });
    if (!target) return;
    await vscode.workspace.fs.writeFile(target, saveDocument(result.deck, result.images));
    const model = await openSlideDocument(target);
    const baseVersion = model.session.editor.version;
    const operations = (await requestView(model, "prepare_imported_tables", model.session.editor.deck)) as Operation[];
    if (operations.length) {
      await assertReady(model);
      await model.session.apply(operations, baseVersion);
      broadcast(model);
      if (!(await model.document.save())) throw new Error("Could not save the imported table row heights.");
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
  register("importDocument", async () => {
    const uri = (await vscode.window.showOpenDialog({ filters: { Ptica: ["ptica"] }, canSelectMany: false }))?.[0];
    if (!uri) return;
    const data = loadDocument(await vscode.workspace.fs.readFile(uri));
    const target = await vscode.window.showSaveDialog({ filters: { "Ptica JSON": ["ptica.json"] } });
    if (!target) return;
    const images = await writeImages(target, data.images);
    await vscode.workspace.fs.writeFile(target, Buffer.from(encodeProject(data.deck, images)));
    await vscode.commands.executeCommand("vscode.openWith", target, "ptica.editor");
  });
  context.subscriptions.push({
    dispose: () => {
      documents.clear();
      loadingDocuments.clear();
      void bridge?.then((server) => server.close()).catch(showError);
    },
  });
}
/** 開いている文書を、MCPの共通層から描画・計測・画像の取り込みができる形にする。描画と計測は表示中の編集画面へ依頼する。 */
function documentHost(model: OpenDocument): HostDocument {
  return {
    editor: model.session.editor,
    tools: model.session.tools,
    proposal: (id) => model.session.proposal(id),
    prepareProposal: (id) => model.session.prepareProposal(id, model.measure),
    async inspect(deck, slideId, version) {
      const panel = viewPanel(model);
      const state: Snapshot = { deck, version, images: model.transfers.get(panel)!.take({}) };
      return (await requestView(model, "inspect_slide", { state, slideId, width: 1280 }, panel)) as Awaited<
        ReturnType<HostDocument["inspect"]>
      >;
    },
    async render(deck, slideId, version, width) {
      const panel = viewPanel(model);
      const state: Snapshot = { deck, version, images: model.transfers.get(panel)!.take(imagesFor(model, deck)) };
      return (await requestView(model, "render_slide", { state, slideId, width }, panel)) as Awaited<ReturnType<HostDocument["render"]>>;
    },
    listFonts: (families) => requestView(model, "list_fonts", { families }),
    async layout(deck, command) {
      const result = (await requestView(model, "layout", { deck, command })) as {
        images?: Record<string, number[]>;
        operations?: Operation[];
        error?: string;
      };
      if (result.error) throw new OperationError("invalid-layout", result.error);
      const staged: string[] = [];
      for (const [id, bytes] of Object.entries(result.images ?? {})) {
        model.stagedImages[id] = Uint8Array.from(bytes);
        staged.push(id);
      }
      return { operations: result.operations!, staged };
    },
    stageImage: (path, baseVersion) => stageWorkspaceImage(model, path, baseVersion),
    releaseImage: (id) => releaseStagedImage(model, id),
    async proposed(id) {
      for (const panel of model.panels) panel.reveal(undefined, true);
      await postProposal(model, id);
    },
  };
}
function showError(error: unknown): void {
  // 利用者には文言だけを見せる（「Error:」などの種類の名前は付けない）。
  void vscode.window.showErrorMessage(error instanceof Error ? error.message : String(error));
}
function activeModel(): OpenDocument {
  const models = [...documents.values()];
  const model = models.find((m) => [...m.panels].some((p) => p.active)) ?? (models.length === 1 ? models[0] : undefined);
  if (!model) throw new Error("Open the slide document to edit.");
  return model;
}
async function openSlideDocument(uri: vscode.Uri): Promise<OpenDocument> {
  await vscode.commands.executeCommand("vscode.openWith", uri, uri.path.endsWith(".ptica") ? "ptica.archive" : "ptica.editor");
  const model = documents.get(uri.toString());
  if (!model) throw toolError("document-open-failed", "Could not open the slide document.");
  return model;
}
function createArchiveModel(document: ArchiveDocument): OpenDocument {
  let model: OpenDocument;
  const session = new DocumentSession(
    document.data.deck,
    async (deck) => {
      document.edit(deck, model.images);
      model.writtenVersion = document.version;
      return true;
    },
    { acceptAsset: (asset) => isStagedImage(model, asset), proposalId: nextProposalId },
  );
  model = {
    document,
    session,
    images: document.data.images,
    stagedImages: Object.create(null),
    imageFiles: {},
    panels: new Set(),
    ready: new Map(),
    transfers: new WeakMap(),
    requests: new Map(),
    decisions: new ProposalDecisions(),
    measure: async (proposal) => {
      const measurement = textMeasurement(proposal);
      return measurement ? ((await requestView(model, "measure", measurement)) as Operation[]) : [];
    },
  };
  connectCustomPreparation(model);
  return model;
}
function getDocument(document: vscode.TextDocument): Promise<OpenDocument> {
  const key = document.uri.toString();
  const loaded = documents.get(key);
  if (loaded) return Promise.resolve(loaded);
  const pending = loadingDocuments.get(key);
  if (pending) return pending;
  const result = loadDocumentModel(document).finally(() => loadingDocuments.delete(key));
  loadingDocuments.set(key, result);
  return result;
}
async function loadDocumentModel(document: vscode.TextDocument): Promise<OpenDocument> {
  let model = documents.get(document.uri.toString());
  if (model) return model;
  const session = new DocumentSession(
    decodeProject(document.getText()),
    async (deck) => {
      assertCurrent(model!);
      for (const asset of deck.assets) {
        if (!model!.images[asset.id]) throw new Error(`Image file not found: ${asset.id}`);
      }
      const text = encodeProject(deck, model!.imageFiles);
      const change = projectTextChange(document.getText(), text);
      if (!change) {
        model!.writtenVersion = document.version;
        return true;
      }
      const edit = new vscode.WorkspaceEdit();
      edit.replace(
        document.uri,
        new vscode.Range(document.positionAt(change.offset), document.positionAt(change.offset + change.length)),
        change.text,
      );
      model!.writingText = text;
      try {
        const applied = await vscode.workspace.applyEdit(edit);
        if (applied && document.getText() === text) model!.writtenVersion = document.version;
        else delete model!.writtenVersion;
        return applied;
      } finally {
        delete model!.writingText;
      }
    },
    { acceptAsset: (asset) => Boolean(model) && isStagedImage(model!, asset), proposalId: nextProposalId },
  );
  model = {
    document,
    session,
    images: Object.create(null),
    stagedImages: Object.create(null),
    imageFiles: projectImages(document.getText()),
    panels: new Set(),
    ready: new Map(),
    transfers: new WeakMap(),
    requests: new Map(),
    decisions: new ProposalDecisions(),
    measure: async (proposal) => {
      const measurement = textMeasurement(proposal);
      return measurement ? ((await requestView(model!, "measure", measurement)) as Operation[]) : [];
    },
  };
  connectCustomPreparation(model);
  await reloadImages(model);
  documents.set(document.uri.toString(), model);
  return model;
}
function connectCustomPreparation(model: OpenDocument): void {
  model.session.prepareCommit = async (deck) => customAssetOperations(deck, await prepareModelCustom(model, deck));
}
async function prepareModelCustom(model: OpenDocument, deck: Deck): Promise<Deck> {
  const elements = customElements(deck).filter((element) => needsCustomSnapshot(element, model.session.editor.extensions));
  if (
    elements.every((element) => {
      const image = customFallbackImage(element, deck);
      return (
        image &&
        model.images[image.assetId] &&
        (element.extension !== VEGA_LITE_ID || element.fallback?.renderer === VEGA_LITE_RENDER_REVISION)
      );
    })
  )
    return deck;
  const version = model.session.editor.version;
  const response = (await requestView(model, "prepare_custom", {
    deck,
    version,
    images: Object.fromEntries(Object.entries(model.images).map(([id, bytes]) => [id, Array.from(bytes)])),
  })) as { version: number; deck: Deck; images: Record<string, number[]> };
  if (response.version !== version || model.session.editor.version !== version)
    throw new Error("The document changed while preparing the fallback image.");
  const errors = validateDeck(response.deck).filter((diagnostic) => diagnostic.severity === "error");
  if (errors.length) throw new Error("The view returned an invalid document.");
  const images: Record<string, Uint8Array> = Object.create(null);
  for (const asset of response.deck.assets) {
    if (deck.assets.some((entry) => entry.id === asset.id)) continue;
    const bytes = response.images[asset.id];
    if (
      !Array.isArray(bytes) ||
      !bytes.length ||
      bytes.length > 32 * 1024 * 1024 ||
      bytes.some((byte) => !Number.isInteger(byte) || byte < 0 || byte > 255)
    )
      throw new Error("Invalid fallback image data.");
    images[asset.id] = new Uint8Array(bytes);
  }
  if (!(model.document instanceof ArchiveDocument)) Object.assign(model.imageFiles, await writeImages(model.document.uri, images));
  Object.assign(model.images, images);
  return response.deck;
}
async function ensureCustomSnapshots(model: OpenDocument): Promise<void> {
  const version = model.session.editor.version;
  const deck = model.session.editor.deck;
  const prepared = await prepareModelCustom(model, deck);
  const operations = customAssetOperations(deck, prepared);
  if (operations.length) {
    await model.session.apply(operations, version);
    broadcast(model);
  }
}
function assertCurrent(model: OpenDocument): void {
  if (model.document instanceof ArchiveDocument) return;
  if (model.verified?.documentVersion === model.document.version && model.verified.editorVersion === model.session.editor.version) return;
  const text = model.document.getText();
  projectImages(text);
  // JSONは保存用の文書を解決した形で読む。Editor の正本（保存用）と同じ形にして比べる。
  const deck = storeDocument(model.session.sdk, decodeProject(text));
  if (JSON.stringify(deck) !== JSON.stringify(model.session.editor.deck))
    throw toolError("document-out-of-sync", "Cannot synchronize JSON changes. Check the document.");
  model.verified = { documentVersion: model.document.version, editorVersion: model.session.editor.version };
}
async function assertReady(model: OpenDocument): Promise<void> {
  if (model.restoringHistory) throw toolError("document-busy", "Restoring history after renaming. Retry when restoration completes.");
  assertCurrent(model);
  await reloadImages(model);
  assertCurrent(model);
}
async function reloadImages(model: OpenDocument): Promise<void> {
  if (model.document instanceof ArchiveDocument) return;
  for (const asset of model.session.editor.deck.assets) {
    if (!model.images[asset.id])
      model.images[asset.id] = await vscode.workspace.fs.readFile(
        vscode.Uri.joinPath(model.document.uri, "..", model.imageFiles[asset.id] ?? assetFile(asset.id)),
      );
  }
}
async function writeImages(uri: vscode.Uri, images: Record<string, Uint8Array>): Promise<Record<string, string>> {
  const files: Record<string, string> = Object.create(null);
  if (!Object.keys(images).length) return files;
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(uri, "../assets"));
  for (const [id, data] of Object.entries(images)) {
    const path = `assets/${createHash("sha256").update(data).digest("hex")}.bin`;
    await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(uri, "..", path), data);
    files[id] = path;
  }
  return files;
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
  const { vector, png, ...metadata } = (await requestView(
    model,
    "decode_image",
    { assetId, images: model.transfers.get(panel)!.take({ [assetId]: bytes }) },
    panel,
  ).catch((error) => {
    releaseStagedImage(model, assetId);
    // 画面側で読めない画像（形式・SVGの内容）は画像の誤りにする。応答の時間切れなどはその種類のまま返す。
    throw error instanceof ToolError ? error : toolError("invalid-image", error instanceof Error ? error.message : String(error));
  })) as Metadata & { vector?: Metadata; png?: number[] };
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
  model.stagedImages[rasterId] = Uint8Array.from(png);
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
    void panel.webview.postMessage({ kind: "release_image", id });
  }
}

function fileState(model: OpenDocument): { title: string; dirty: boolean; restoring: boolean } {
  return {
    title: model.document.uri.path
      .split("/")
      .pop()!
      .replace(/\.ptica(?:\.json)?$/i, ""),
    dirty: model.document.isDirty,
    restoring: Boolean(model.restoringHistory),
  };
}
function postFileState(model: OpenDocument): void {
  for (const panel of model.panels) void panel.webview.postMessage({ kind: "file_state", ...fileState(model) });
}
function snapshot(model: OpenDocument, panel: vscode.WebviewPanel, resetImages = false): Snapshot {
  return {
    extensions: model.session.editor.extensions.capabilities(),
    ...fileState(model),
    deck: model.session.editor.deck,
    version: model.session.editor.version,
    images: model.transfers.get(panel)!.take(model.images, resetImages),
    proposals: model.session.tools.pending().map((p) => ({ id: p.id, label: p.label })),
  };
}
/** 提案を画面へ送る。文書が更新されていれば載せ直して計測し、競合した提案は内容なしで送る。 */
async function postProposal(model: OpenDocument, id: string, panels: Iterable<vscode.WebviewPanel> = model.panels): Promise<void> {
  const pending = model.session.tools.pending().find((p) => p.id === id);
  if (!pending) throw model.session.proposalError(id);
  let proposal: Pick<Proposal, "preview" | "changes">;
  try {
    proposal = await model.session.prepareProposal(id, model.measure);
  } catch {
    proposal = { preview: null, changes: pending.proposal.changes };
  }
  for (const panel of panels)
    void panel.webview.postMessage({
      kind: "proposal",
      id,
      label: pending.label,
      version: model.session.editor.version,
      proposal: { preview: proposal.preview, changes: proposal.changes },
      images: model.transfers.get(panel)!.take(proposal.preview ? imagesFor(model, proposal.preview) : {}),
    });
}
function broadcast(model: OpenDocument): void {
  for (const panel of model.panels) void panel.webview.postMessage({ kind: "state", state: snapshot(model, panel) });
}
function viewPanel(model: OpenDocument): vscode.WebviewPanel {
  const panel = [...model.panels].find((panel) => panel.visible) ?? [...model.panels][0];
  if (!panel) throw toolError("editor-not-open", "Open the slide editor for measurement using open_document.");
  return panel;
}
function requestView(model: OpenDocument, method: string, args?: unknown, panel = viewPanel(model)): Promise<unknown> {
  const id = ++requestId;
  return new Promise((resolve, reject) => {
    const timeout = setTimeout(() => {
      model.requests.delete(id);
      reject(toolError("editor-timeout", `The editor did not respond to ${method}. Wait briefly and retry.`));
    }, 10000);
    model.requests.set(id, {
      resolve: (value) => {
        clearTimeout(timeout);
        resolve(value);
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
      .then(() => (model.requests.has(id) ? panel.webview.postMessage({ kind: "request", id, method, args }) : false))
      .then(
        (sent) => {
          if (!sent) failed(new Error(`Cannot send the request to the editor (${method}).`));
        },
        (error) => failed(new Error(String(error))),
      );
  });
}
async function dispatch(model: OpenDocument, method: string, args: unknown, panel?: vscode.WebviewPanel): Promise<unknown> {
  if (method === "ready") return true;
  if (method === "showProposal") {
    await postProposal(model, (args as { id: string }).id, panel ? [panel] : model.panels);
    return true;
  }
  if (method === "state") return snapshot(model, panel ?? viewPanel(model), true);
  if (method === "transact") {
    const input = args as { baseVersion: number; operations: Operation[]; images: Record<string, number[]> };
    await assertReady(model);
    if (input.baseVersion !== model.session.editor.version) throw new Error("The document changed.");
    const proposal = model.session.editor.propose({ baseVersion: input.baseVersion, operations: input.operations, origin: "user" });
    if (!proposal.preview) throw new Error("Invalid operation.");
    const images = Object.fromEntries(Object.entries(input.images ?? {}).map(([id, data]) => [id, new Uint8Array(data)]));
    for (const [id, data] of Object.entries(images)) {
      if (!proposal.preview.assets.some((asset) => asset.id === id)) throw new Error("The document does not contain this image.");
      if (model.images[id] && !Buffer.from(model.images[id]).equals(data)) throw new Error("An image with this ID already exists.");
    }
    const oldFiles = model.imageFiles;
    if (!(model.document instanceof ArchiveDocument))
      model.imageFiles = Object.assign(Object.create(null), oldFiles, await writeImages(model.document.uri, images));
    Object.assign(model.images, images);
    let added: readonly Operation[];
    try {
      added = await model.session.apply(input.operations, input.baseVersion);
    } catch (error) {
      try {
        if (!(model.document instanceof ArchiveDocument)) model.imageFiles = projectImages(model.document.getText());
      } catch {
        model.imageFiles = oldFiles;
      }
      for (const id of Object.keys(images)) delete model.images[id];
      throw error;
    }
    if (model.writtenVersion === model.document.version)
      model.verified = { documentVersion: model.document.version, editorVersion: model.session.editor.version };
    // Committing adds the fallback images of changed charts. Send them back, so that the view keeps the same document:
    // without them, the next undo did not apply in the view, which then took in the whole document again.
    const addedImages = Object.fromEntries(
      added.flatMap((op) => (op.type === "insertAsset" && model.images[op.asset.id] ? [[op.asset.id, model.images[op.asset.id]!]] : [])),
    );
    return {
      version: model.session.editor.version,
      operations: added,
      images: panel ? model.transfers.get(panel)!.take(addedImages) : {},
    };
  }
  if (method === "undo" || method === "redo") {
    await vscode.commands.executeCommand(method);
    return true;
  }
  if (method === "download") {
    const input = args as { data: number[]; name: string };
    if (
      !["template.ptica", "template-set.ptica", "slide.png", "slides.pdf"].includes(input.name) ||
      !Array.isArray(input.data) ||
      input.data.length > 100 * 1024 * 1024 ||
      input.data.some((n) => !Number.isInteger(n) || n < 0 || n > 255)
    )
      throw new Error("Invalid output data.");
    const target = await vscode.window.showSaveDialog({ defaultUri: vscode.Uri.joinPath(model.document.uri, "..", input.name) });
    if (target) await vscode.workspace.fs.writeFile(target, new Uint8Array(input.data));
    return Boolean(target);
  }
  if (method === "rename") {
    const name = (args as { name?: unknown } | undefined)?.name;
    if (
      typeof name !== "string" ||
      !name.trim() ||
      name !== name.trim() ||
      /[\\/:*?"<>|]/.test(name) ||
      /[. ]$/.test(name) ||
      [...name].some((char) => char.charCodeAt(0) < 32)
    )
      throw new Error("Enter a valid filename.");
    const source = model.document.uri;
    const suffix = source.path.match(/\.ptica(?:\.json)?$/i)?.[0];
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
    try {
      if (!(await vscode.workspace.applyEdit(edit))) throw new Error("Could not rename the file. Check the filename and permissions.");
    } catch (error) {
      archiveRenames.delete(target.toString());
      throw error;
    }
    return name;
  }
  if (method === "save") {
    if (model.document instanceof ArchiveDocument) return vscode.commands.executeCommand("workbench.action.files.save");
    return model.document.save();
  }
  if (method === "loadDocumentSource") {
    const [uri] =
      (await vscode.window.showOpenDialog({
        title: "Select a presentation to import",
        canSelectMany: false,
        filters: { Ptica: ["ptica.json", "ptica"] },
      })) ?? [];
    if (!uri) return null;
    const read = async (file: vscode.Uri) => {
      if ((await vscode.workspace.fs.stat(file)).size > 100 * 1024 * 1024) throw new Error("Files must be at most 100 MiB.");
      return vscode.workspace.fs.readFile(file);
    };
    const data = await loadDocumentSource(uri.path, await read(uri), (path) => read(vscode.Uri.joinPath(uri, "..", path)));
    return { deck: data.deck, images: Object.fromEntries(Object.entries(data.images).map(([id, bytes]) => [id, Array.from(bytes)])) };
  }
  if (method === "newDocument") return vscode.commands.executeCommand("ptica.newDocument");
  if (method === "importPptx") return vscode.commands.executeCommand("ptica.importPptx");
  if (method === "open") return vscode.commands.executeCommand("ptica.open");
  if (method === "exportPptx") {
    await exportFile(model, "pptx");
    return true;
  }
  if (method === "accept" || method === "reject") {
    const id = (args as { id: string }).id;
    return model.decisions.run(id, method, () => decideProposal(model, method, id));
  }
  throw new Error("Unsupported operation.");
}
/**
 * 利用者が画面で反映・破棄する。すでに同じ結果になっている提案は、誤りにせずそのまま終える（利用者の意図は満たされている）。
 * 使えない提案の理由は、AI向けの文言（read_deckで読み直す等）ではなく利用者向けの文言で返す。
 */
async function decideProposal(model: OpenDocument, method: "accept" | "reject", id: string): Promise<true> {
  const outcome = decisionOutcome(model.session.tools.proposalStatus(id).status, method);
  if (outcome === "done") return true;
  if (outcome !== "proceed") throw new Error(outcome.message);
  if (method === "reject") {
    model.session.tools.reject(id);
    pruneStagedImages(model);
    broadcast(model);
    return true;
  }
  await assertReady(model);
  const proposal = await model.session.prepareProposal(id, model.measure);
  const images = imagesFor(model, proposal.preview!);
  if (!(model.document instanceof ArchiveDocument)) {
    const missing = Object.fromEntries(Object.entries(images).filter(([key]) => !model.imageFiles[key]));
    Object.assign(model.imageFiles, await writeImages(model.document.uri, missing));
  }
  Object.assign(model.images, images);
  await model.session.accept(id, model.measure);
  pruneStagedImages(model);
  if (model.writtenVersion === model.document.version)
    model.verified = { documentVersion: model.document.version, editorVersion: model.session.editor.version };
  broadcast(model);
  return true;
}
async function exportFile(model: OpenDocument, kind: "pptx" | "ptica", output?: vscode.Uri): Promise<void> {
  if (model.panels.size) await requestView(model, "flush");
  await assertReady(model);
  const target =
    output ??
    (await vscode.window.showSaveDialog({
      defaultUri: vscode.Uri.joinPath(
        model.document.uri,
        "..",
        `${model.document.uri.path
          .split("/")
          .at(-1)!
          .replace(/\.ptica(?:\.json)?$/i, "")}.${kind}`,
      ),
      filters: { [kind]: [kind] },
    }));
  if (!target) return;
  await assertReady(model);
  if (kind === "ptica" && model.document instanceof ArchiveDocument && target.toString() === model.document.uri.toString()) {
    await vscode.commands.executeCommand("workbench.action.files.save");
    return;
  }
  const preparedDeck = await prepareModelCustom(model, model.session.editor.deck);
  const result =
    kind === "pptx"
      ? exportPptx(model.session.editor.drawingDeck(preparedDeck), {
          extensions: model.session.editor.extensions,
          resolveAsset: (asset) => model.images[asset.id]!,
        })
      : { data: saveDocument(preparedDeck, model.images), diagnostics: [] };
  await vscode.workspace.fs.writeFile(target, result.data);
  void vscode.window.showInformationMessage(`Exported ${kind} with ${result.diagnostics.length} diagnostics.`);
}

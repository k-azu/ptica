import { randomBytes, randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { kpiJsonExporter } from "@ptica/example-kpi";
import {
  createEmptyDeck,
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
import { autoSaveDelay, DocumentAutoSave } from "./auto-save.ts";
import { startBridge } from "./bridge.ts";
import { MAX_BACKUP_BYTES } from "./document-backup.ts";
import {
  archiveFormat,
  checkFileSize,
  type DocumentFormat,
  encodeArchive,
  limitSavedFile,
  MAX_DOCUMENT_FILE_BYTES,
  opensWithoutFile,
  textTabCounts,
} from "./document-format.ts";
import { loadDocumentSource } from "./document-source.ts";
import { documentExtensions, needsCustomSnapshot } from "./extensions.ts";
import { FileChangeReader } from "./file-change-reader.ts";
import { callHostTool, type HostDocument, type HostWorkspace, hostToolDefinitions } from "./host-tools.ts";
import type { ImportedImage } from "./image-paths.ts";
import { readWorkspaceImage } from "./image-source.ts";
import { ImageTransfer } from "./image-transfer.ts";
import { encodeProject } from "./project.ts";
import { projectFormat } from "./project-format.ts";
import { acceptWithImages, decisionOutcome, ProposalDecisions } from "./proposal-decisions.ts";
import type { Reply, Request, Snapshot } from "./protocol.ts";
import { DocumentSession } from "./session.ts";
import { setupAI, setupNotice } from "./setup.ts";
import { SlideDocument, type SlideHistory } from "./slide-document.ts";
import { ToolError, toolError } from "./tool-error.ts";
import { textMeasurement } from "./view-data.ts";
import { createProjectDocument, documentPath, folderPath, listedFrom } from "./workspace-documents.ts";

interface OpenDocument {
  autoSave?: DocumentAutoSave;
  restoringHistory?: boolean;
  document: SlideDocument;
  session: DocumentSession;
  images: Record<string, Uint8Array>;
  stagedImages: Record<string, Uint8Array>;
  panels: Set<vscode.WebviewPanel>;
  ready: Map<vscode.WebviewPanel, { promise: Promise<void>; resolve(): void }>;
  transfers: WeakMap<vscode.WebviewPanel, ImageTransfer>;
  requests: Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>;
  /** 処理中の反映・破棄。同じ提案への重なった依頼（ボタンの連続クリックなど）をまとめる。 */
  decisions: ProposalDecisions;
  measure: (proposal: Proposal) => Promise<Operation[]>;
}
const documents = new Map<string, OpenDocument>();
const viewTypeOf = (document: SlideDocument) => (document.extension === ".ptica" ? "ptica.archive" : "ptica.editor");
/** Another editor has the file of the document open, such as a text or hex editor, with its own copy of the file. */
const otherEditorOpen = (document: SlideDocument) => {
  const uri = document.uri.toString();
  // VS Code loads no text of a binary file, such as a .ptica archive in a diff of Source Control, unless asked to open it
  // anyway, and has no copy to save then.
  const text = textTabCounts(
    document,
    vscode.workspace.textDocuments.some((open) => open.uri.toString() === uri),
  );
  return vscode.window.tabGroups.all.some((group) =>
    group.tabs.some(({ input }) => {
      if (input instanceof vscode.TabInputCustom) return input.viewType !== viewTypeOf(document) && input.uri.toString() === uri;
      if (input instanceof vscode.TabInputNotebook) return input.uri.toString() === uri;
      if (input instanceof vscode.TabInputText) return text && input.uri.toString() === uri;
      if (input instanceof vscode.TabInputNotebookDiff) return input.original.toString() === uri || input.modified.toString() === uri;
      if (input instanceof vscode.TabInputTextDiff) return text && (input.original.toString() === uri || input.modified.toString() === uri);
      // The merge editor, whose tab is in the proposed API, edits the file as its result.
      const result = (input as { result?: unknown } | undefined)?.result;
      return result instanceof vscode.Uri && result.toString() === uri;
    }),
  );
};
/**
 * Save a slide document through VS Code, which then moves its save point. VS Code also saves the other editors of the
 * file, which would write their copy and its unsaved changes over the slides, so another open editor stops the save.
 */
async function saveThroughVsCode(document: SlideDocument): Promise<boolean> {
  if (otherEditorOpen(document))
    throw new Error(
      `${document.uri.path.split("/").pop()} is also open in another editor, which VS Code would save with the slides. Close it without saving its changes, then save the slides.`,
    );
  // VS Code reports a failure when another editor of the file saves nothing, such as a diff of an archive without its
  // text. The slides are saved when they have no unsaved edits.
  return Boolean(await vscode.workspace.save(document.uri)) || !document.isDirty;
}
/**
 * Refuse to write a file that its editor would not open, or the file of a document open in the slide editor, which would
 * keep its version, and whose unsaved edits would meet the written file. `action` names the command, such as "export to".
 * A file of `anyName` may have another extension, but not the one of slide documents of another kind.
 */
async function checkOutput(target: vscode.Uri, extension: string, action: string, anyName = false): Promise<void> {
  const path = target.path.toLowerCase();
  const Action = `${action[0]!.toUpperCase()}${action.slice(1)}`;
  if (!anyName && !path.endsWith(extension)) throw new Error(`${Action} a ${extension} file.`);
  // The slide editor opens these files, and reads only their formats.
  const slides = path.endsWith(".ptica.json") ? ".ptica.json" : path.endsWith(".ptica") ? ".ptica" : undefined;
  if (slides && slides !== extension) throw new Error(`${Action} a ${extension} file that is not a ${slides} document.`);
  // A renamed document waits in its tab to open at the path, with its history.
  const waiting = [...renamedDocuments].filter(([, entry]) => entry.confirmed).map(([key]) => vscode.Uri.parse(key));
  if ((await documentAt(target)) || (await fileOf(target, waiting)))
    throw new Error(`${target.path.split("/").pop()} is open in an editor. Close it, or ${action} another file.`);
}
/** The open document whose file is at the target, also under other letter cases on a file system that ignores them. */
async function documentAt(target: vscode.Uri): Promise<OpenDocument | undefined> {
  const models = [...documents.values()];
  const uri = await fileOf(
    target,
    models.map((model) => model.document.uri),
  );
  return uri && models.find((model) => model.document.uri === uri);
}
/**
 * The URI that names the file at the target: the same URI, or one whose names differ only in case where the file system
 * finds the file under the target's names and does not list them.
 */
async function fileOf(target: vscode.Uri, uris: readonly vscode.Uri[]): Promise<vscode.Uri | undefined> {
  const exact = uris.find((uri) => uri.toString() === target.toString());
  if (exact) return exact;
  for (const uri of uris) {
    if (uri.scheme !== target.scheme || uri.authority !== target.authority || listedFrom(target.path, uri.path) === undefined) continue;
    if (await existsAs(target, uri)) continue;
    try {
      await vscode.workspace.fs.stat(target);
      return uri;
    } catch (error) {
      if (!(error instanceof vscode.FileSystemError && error.code === "FileNotFound")) throw error;
    }
  }
  return undefined;
}
/**
 * Whether a file is at the path with the letter cases of its names, from the first name that differs from the other
 * path, when the paths differ only in case. A file system that ignores case finds the file under any case, but lists its
 * names as they are. A path that differs in more is found by the file system, so that a file whose name differs only in
 * case is found where the file system ignores case.
 */
async function existsAs(uri: vscode.Uri, other: vscode.Uri): Promise<boolean> {
  const names = uri.path.split("/");
  const from = listedFrom(uri.path, other.path);
  try {
    if (from === undefined) {
      await vscode.workspace.fs.stat(uri);
      return true;
    }
    for (let index = from; index < names.length; index++) {
      const entries = await vscode.workspace.fs.readDirectory(uri.with({ path: folderPath(uri.path, index) }));
      if (!entries.some(([name]) => name.normalize() === names[index]!.normalize())) return false;
    }
    return true;
  } catch (error) {
    if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return false;
    throw error;
  }
}
/**
 * The history of a renamed document, until a document opens at the new path. VS Code keeps the document at the old path
 * open during the rename, and the edits made in it are taken when it closes or the new document opens. `confirmed` is
 * set once the rename has happened. A rename may take long, such as a move to another drive, so the history is kept
 * without a time limit, as VS Code keeps its own backups of renamed documents. `adopt` is set for a .ptica.json moved to
 * another folder without its images, which it writes there when it opens.
 */
interface RenamedDocument {
  history: SlideHistory;
  /** The document at the old path, whose history is taken again while it stays open, with the edits made since. */
  document?: SlideDocument;
  source: vscode.Uri;
  viewType: string;
  confirmed: boolean;
  adopt: boolean;
}
const PTICA_GLOB = "[pP][tT][iI][cC][aA]";
/** The histories of renamed documents, by the new URI. */
const renamedDocuments = new Map<string, RenamedDocument>();
// Documents whose file is being renamed, or a folder of it. VS Code then reverts the document at the old path.
const movedAway = new WeakSet<SlideDocument>();
/** A rename that did not happen leaves the document at its path. */
const stay = (document: SlideDocument) => {
  movedAway.delete(document);
  document.stay();
};
const hasUnsavedVersion = (history: SlideHistory) => history.states[history.index] !== history.saved;
const parentOf = (uri: string) => uri.slice(0, uri.lastIndexOf("/"));
let requestId = 0;
// 提案IDは開いている全文書で1つの連番にする。AIが文書を取り違えても、別の文書の提案を指さない。
let proposalSequence = 0;
const nextProposalId = () => `p${++proposalSequence}`;
/** What the extension returns only to its integration tests, which VS Code runs in the test mode of extensions. */
export interface PticaTestApi {
  /**
   * The current version of an open document as the JSON text of a .ptica.json file without images, whether it is
   * unsaved, how many times the extension has finished reading its file again after a change on disk, and whether it
   * still reports the edits of a history to VS Code.
   */
  document(uri: vscode.Uri): { text: string; dirty: boolean; reloads: number; restoring: boolean } | undefined;
  /** Replace the content of an open document with one edit that undo reverses. Its images must be in the document already. */
  replaceDocument(uri: vscode.Uri, deck: Deck): void;
  /** The error messages that the extension has shown. */
  errors(): string[];
  /** Send a request from the slide editor of an open document, as its view does. */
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
      // The editors open names whose extensions have other letter cases too, which globs match only by their letters.
      const files = await vscode.workspace.findFiles(
        `**/*.{${PTICA_GLOB},${PTICA_GLOB}.[jJ][sS][oO][nN]}`,
        "**/{node_modules,.git,.ptica}/**",
      );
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
    // The slide editor works without AI integration.
    if (vscode.workspace.isTrusted && vscode.workspace.workspaceFolders?.length)
      await ensureBridge().catch((error: unknown) => {
        void vscode.window.showWarningMessage(
          `Ptica AI integration is not available: ${error instanceof Error ? error.message : String(error)}`,
        );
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
        dirty: () => !model.restoringHistory && model.document.isDirty && model.panels.size > 0,
        prepare: async () => {
          for (const view of model.panels) if (!(await requestView(model, "auto_save_ready", undefined, view))) return false;
          return true;
        },
        save: () => saveThroughVsCode(model.document),
        error: (error) => {
          autoSaveOutput.appendLine(`${model.document.uri.toString()}: ${String(error)}`);
          void (async () => {
            // The unsaved edits of a renamed document move with it.
            if (await model.document.moved().catch(() => false)) return;
            const action = await vscode.window.showWarningMessage(
              "Ptica autosave failed. Unsaved changes are available. Try saving manually.",
              "Show details",
            );
            if (action) autoSaveOutput.show(true);
          })();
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
  // Weak, so that a document closed before its editor resolves leaves no history behind.
  const restoringHistories = new WeakMap<SlideDocument, SlideHistory>();
  // Reads of a changed file that finished, for the integration tests.
  const reloads = new WeakMap<SlideDocument, number>();
  const restoringSavePoint = new Set<SlideDocument>();
  const keepRenamed = (key: string, entry: RenamedDocument) => renamedDocuments.set(key, entry);
  const within = (key: string, uri: vscode.Uri) => key === uri.toString() || key.startsWith(`${uri.toString()}/`);
  // A later operation on its paths shows that a rename did not happen: the file at the old path is deleted, or a file is
  // created at the new path. The history is then dropped, so that it does not reach another file at the new path.
  const dropUnconfirmed = (uris: readonly vscode.Uri[], at: "source" | "target") => {
    for (const [key, entry] of [...renamedDocuments]) {
      if (entry.confirmed || !uris.some((uri) => within(at === "source" ? entry.source.toString() : key, uri))) continue;
      renamedDocuments.delete(key);
      if (entry.document) stay(entry.document);
    }
  };
  // The edits made at the old path after the history was taken, as during a move to another drive.
  const retake = async (entry: RenamedDocument) => {
    const old = entry.document && documents.get(entry.document.uri.toString());
    if (!old || old.document !== entry.document || !movedAway.has(old.document)) return;
    if (old.panels.size) await requestView(old, "flush").catch(() => {});
    entry.history = await old.document.captureSettledHistory();
  };
  // VS Code opens the document at the new path of a rename only when its tab is shown. Until then, VS Code does not count
  // its edits as unsaved, does not back them up, and does not ask to save them when it closes, and a .ptica.json moved
  // without its images does not write them next to it. Such a document is therefore opened behind the editor in front of
  // its group, which stays in front.
  // Each document is opened once. One that cannot open opens when its tab is shown, as VS Code does.
  const opened = new WeakSet<RenamedDocument>();
  const tabUri = ({ input }: vscode.Tab) =>
    input instanceof vscode.TabInputCustom || input instanceof vscode.TabInputText ? input.uri.toString() : undefined;
  const openRenamed = async () => {
    for (const [key, entry] of renamedDocuments) {
      if (!entry.confirmed || !(hasUnsavedVersion(entry.history) || entry.adopt) || documents.has(key) || opened.has(entry)) continue;
      const tabs = vscode.window.tabGroups.all.flatMap((group) => group.tabs);
      // VS Code shows the tab at the old path in front while it replaces it, until it closes it.
      if (tabs.some((tab) => tabUri(tab) === entry.source.toString())) continue;
      const group = vscode.window.tabGroups.all.find((candidate) =>
        candidate.tabs.some(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === key),
      );
      if (!group) continue;
      opened.add(entry);
      try {
        const front = group.activeTab;
        const options = { viewColumn: group.viewColumn, preserveFocus: true, preview: false };
        await vscode.commands.executeCommand("vscode.openWith", vscode.Uri.parse(key), entry.viewType, options);
        // The API reopens editors of files and diffs. Another editor in front, such as a webview or a terminal, cannot be
        // brought back, and the document stays in front of it.
        const input = front?.input;
        const shown = { ...options, preview: front?.isPreview ?? false };
        if (input instanceof vscode.TabInputText) await vscode.window.showTextDocument(input.uri, shown);
        else if (input instanceof vscode.TabInputTextDiff || input instanceof vscode.TabInputNotebookDiff)
          await vscode.commands.executeCommand("vscode.diff", input.original, input.modified, front!.label, shown);
        else if (input instanceof vscode.TabInputNotebook)
          await vscode.commands.executeCommand("vscode.openWith", input.uri, input.notebookType, shown);
        else if (input instanceof vscode.TabInputCustom && input.uri.toString() !== key)
          await vscode.commands.executeCommand("vscode.openWith", input.uri, input.viewType, shown);
      } catch (error) {
        showError(error);
      }
    }
  };
  context.subscriptions.push(
    vscode.window.tabGroups.onDidChangeTabs(({ closed }) => {
      // A renamed document whose tab closes before it opens was never shown, and VS Code did not ask to save it.
      // Reopening the file in another editor closes the tab too. A rename that replaces the file of an open document
      // closes the tab of that document, while the tab of the renamed one stays at the old path or the new one.
      const tabs = vscode.window.tabGroups.all.flatMap((group) => group.tabs);
      for (const { input } of closed) {
        if (!(input instanceof vscode.TabInputCustom)) continue;
        const entry = renamedDocuments.get(input.uri.toString());
        if (!entry || entry.viewType !== input.viewType || documents.has(input.uri.toString())) continue;
        if (tabs.some((tab) => tabUri(tab) === input.uri.toString() || tabUri(tab) === entry.source.toString())) continue;
        renamedDocuments.delete(input.uri.toString());
        if (hasUnsavedVersion(entry.history))
          void vscode.window.showWarningMessage(
            `The unsaved edits of ${input.uri.path.split("/").pop()} were discarded with its tab, which closed before it was shown after a rename.`,
          );
      }
      void openRenamed();
    }),
    vscode.workspace.onDidRenameFiles(({ files }) => {
      for (const { newUri } of files) {
        const target = newUri.toString();
        for (const [key, entry] of renamedDocuments) {
          if (key !== target && !key.startsWith(`${target}/`)) continue;
          entry.confirmed = true;
        }
      }
      void openRenamed();
    }),
    vscode.workspace.onDidDeleteFiles(({ files }) => dropUnconfirmed(files, "source")),
    vscode.workspace.onDidCreateFiles(({ files }) => dropUnconfirmed(files, "target")),
    vscode.workspace.onWillRenameFiles((event) => {
      event.waitUntil(
        (async () => {
          for (const { oldUri, newUri } of event.files) {
            const source = oldUri.toString();
            // A history that waits for its tab moves with a second rename, which leaves no file at the path before it.
            for (const [key, entry] of [...renamedDocuments]) {
              if (key !== source && !key.startsWith(`${source}/`)) continue;
              renamedDocuments.delete(key);
              const target = newUri.toString() + key.slice(source.length);
              // A history renamed to another format stays behind, as an open document renamed to it does.
              const extension = entry.viewType === "ptica.archive" ? ".ptica" : ".ptica.json";
              if (!vscode.Uri.parse(target).path.toLowerCase().endsWith(extension)) {
                if (hasUnsavedVersion(entry.history))
                  showError(
                    new Error(
                      `Cannot keep the unsaved edits of ${entry.source.path.split("/").pop()} after the rename: ${vscode.Uri.parse(target).path.split("/").pop()} is not a ${extension} file.`,
                    ),
                  );
                continue;
              }
              keepRenamed(target, {
                ...entry,
                source: vscode.Uri.parse(key),
                confirmed: false,
                adopt: entry.adopt || (entry.viewType === "ptica.editor" && key === source && parentOf(key) !== parentOf(target)),
              });
            }
            for (const [key, model] of documents) {
              // A renamed folder moves the open documents in it.
              if (key !== source && !key.startsWith(`${source}/`)) continue;
              const target = vscode.Uri.parse(newUri.toString() + key.slice(source.length));
              try {
                // Edits still in the view and saves that have started reach the document first. A view that does not
                // answer, such as during IME composition, keeps its last input.
                if (model.panels.size) await requestView(model, "flush").catch(() => {});
                // VS Code checks the new path before it asks the extension, so a file there is one that the rename replaces.
                const document = model.document;
                const otherFormat = !target.path.toLowerCase().endsWith(document.extension);
                // A save during the rename no longer writes a file at the old path. The history waits for the saves
                // that have started, also for a document renamed to another format.
                const history = await document.captureSettledHistory(otherFormat ? undefined : target);
                // A document renamed to another format opens from its file, in another editor.
                if (otherFormat) {
                  if (document.isDirty) throw new Error(`${target.path.split("/").pop()} is not a ${document.extension} file.`);
                  continue;
                }
                movedAway.add(document);
                keepRenamed(target.toString(), {
                  history,
                  document,
                  source: document.uri,
                  viewType: viewTypeOf(document),
                  confirmed: false,
                  // A renamed folder takes the images with the file.
                  adopt: document.extension === ".ptica.json" && key === source && parentOf(key) !== parentOf(target.toString()),
                });
              } catch (error) {
                // The other documents are still handed over.
                showError(
                  new Error(
                    `Cannot keep the unsaved edits of ${model.document.uri.path.split("/").pop()} after the rename: ${error instanceof Error ? error.message : String(error)}`,
                  ),
                );
              }
            }
          }
        })(),
      );
    }),
  );
  const read = async (path: vscode.Uri, limit = MAX_DOCUMENT_FILE_BYTES) => {
    checkFileSize((await vscode.workspace.fs.stat(path)).size, limit);
    return vscode.workspace.fs.readFile(path);
  };
  const storage = {
    read,
    exists: async (path: vscode.Uri) => {
      try {
        await vscode.workspace.fs.stat(path);
        return true;
      } catch (error) {
        if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return false;
        throw error;
      }
    },
    write: async (path: vscode.Uri, bytes: Uint8Array) => {
      await vscode.workspace.fs.writeFile(path, bytes);
    },
    remove: async (path: vscode.Uri) => {
      await vscode.workspace.fs.delete(path);
    },
  };
  // Both formats open as custom documents: the extension keeps each version and its images, and writes the file to
  // save. Editing a .ptica.json document does not rewrite its text.
  const slideProvider = (format: () => DocumentFormat) => {
    const edits = new vscode.EventEmitter<
      vscode.CustomDocumentEditEvent<SlideDocument> | vscode.CustomDocumentContentChangeEvent<SlideDocument>
    >();
    context.subscriptions.push(edits);
    const provider: vscode.CustomEditorProvider<SlideDocument> = {
      // VS Code takes each event by its kind: an edit with undo and redo, or a change that leaves the document unsaved
      // until a save or a revert. The API asks an editor to fire only one kind. VS Code 1.144, which the scenarios run,
      // handles both, and the save point of a dropped edit, the replay of a history and a failed revert rely on it.
      onDidChangeCustomDocument: edits.event as vscode.Event<vscode.CustomDocumentEditEvent<SlideDocument>>,
      openCustomDocument: async (uri, openContext) => {
        const documentFormat = format();
        // The history of a rename stays until the document opens, so that a failed open can be tried again. Only the
        // editor of its format takes it.
        const waiting = renamedDocuments.get(uri.toString());
        const pending =
          waiting?.viewType === (documentFormat.extension === ".ptica" ? "ptica.archive" : "ptica.editor") ? waiting : undefined;
        let transferred = pending;
        let bytes: Uint8Array = new Uint8Array();
        let readError: { error: unknown } | undefined;
        try {
          bytes = await read(uri, documentFormat.maxFileBytes);
        } catch (error) {
          readError = { error };
        }
        // A file that cannot be read opens from the history of a rename or from a backup, which `opensWithoutFile` decides.
        const opens = (history: boolean) =>
          !readError ||
          opensWithoutFile(readError.error, {
            history,
            backup: Boolean(openContext.backupId),
            missing: readError.error instanceof vscode.FileSystemError && readError.error.code === "FileNotFound",
          });
        if (!opens(Boolean(transferred))) throw readError!.error;
        // A file at the old path means that the rename did not happen, or that the file came back. A file at the new
        // path that changed after the rename is reported as a change on disk when the document saves.
        if (transferred && (await existsAs(transferred.source, uri))) {
          const unsaved = hasUnsavedVersion(transferred.history);
          renamedDocuments.delete(uri.toString());
          if (transferred.document) stay(transferred.document);
          transferred = undefined;
          if (!opens(false)) throw readError!.error;
          if (unsaved)
            showError(
              new Error(
                `${uri.path.split("/").pop()} opens from its file, without the unsaved edits from before the rename, because a file is at its old path.`,
              ),
            );
        }
        if (transferred) await retake(transferred);
        const backup = openContext.backupId && !transferred;
        const document = await SlideDocument.open(uri, bytes, storage, documentFormat, {
          // A backup can be a .ptica archive with all images, up to the limit of archives.
          backup: backup ? () => read(vscode.Uri.parse(openContext.backupId!), MAX_BACKUP_BYTES) : undefined,
          history: transferred?.history,
          moved: transferred?.adopt ?? false,
          report: (error) =>
            showError(new Error(`${uri.path.split("/").pop()}: ${error instanceof Error ? error.message : String(error)}`)),
        });
        if (pending && renamedDocuments.get(uri.toString()) === pending) renamedDocuments.delete(uri.toString());
        // A document restored from a backup has one unsaved version after the saved version. VS Code is told of the
        // edit between them, so that undo after a later edit does not return to VS Code's save point.
        const history = transferred?.history ?? (backup ? document.captureHistory() : undefined);
        if (history) restoringHistories.set(document, history);
        const model = createModel(document);
        model.restoringHistory = Boolean(history);
        document.onEdit = (edit) => {
          edits.fire({ document, ...edit });
          postFileState(model);
          model.autoSave?.changed();
        };
        document.onRestore = (data) => {
          // A version that the session rejects is not reported to the view.
          const baseVersion = model.session.editor.version;
          const operations = model.session.ingest(data.deck);
          model.images = data.images;
          if (!operations.length) broadcast(model);
          else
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
          // After the content, so that the view shows the restored version first.
          postFileState(model);
          model.autoSave?.changed();
        };
        // VS Code does not watch the file of a custom document. Changes on disk, such as from Git, appear while the
        // document has no unsaved edits. The images of a .ptica.json document may arrive after its text. Patterns
        // without a folder keep the watchers from watching the folders below, which may be large outside a workspace.
        const folder = vscode.Uri.joinPath(uri, "..");
        const watchers = [vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(folder, "*"))];
        if (documentFormat.extension === ".ptica.json")
          watchers.push(vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(vscode.Uri.joinPath(folder, "assets"), "*")));
        // Images that changed, which the document reads again when it uses them.
        const changedImages: vscode.Uri[] = [];
        // The error of a failed read is shown once until the file changes again.
        let reported = false;
        const finished = () => reloads.set(document, (reloads.get(document) ?? 0) + 1);
        const reader = new FileChangeReader(
          async () => {
            // When the file differs from the saved version, edits still in the view reach the document first, so that
            // they count as unsaved. During IME composition, the file is read later. The view is not asked after the
            // extension's own saves.
            // A view that does not answer is asked again later.
            const settle = async () => !model.panels.size || Boolean(await requestView(model, "auto_save_ready").catch(() => false));
            // The document keeps the changes until it has checked them.
            if (!(await document.reload(settle, changedImages.splice(0)))) return false;
            postFileState(model);
            finished();
            return true;
          },
          (error) => {
            if (!reported) showError(new Error(`Cannot read the changed file: ${error instanceof Error ? error.message : String(error)}`));
            reported = true;
            finished();
          },
        );
        const reload = (changed: vscode.Uri) => {
          // A change to an image also reads a file that could not be read for want of it.
          if (changed.toString().startsWith(`${vscode.Uri.joinPath(folder, "assets").toString()}/`)) changedImages.push(changed);
          else if (changed.toString() === uri.toString()) reported = false;
          else return;
          reader.changed();
        };
        for (const watcher of watchers) {
          watcher.onDidChange(reload);
          watcher.onDidCreate(reload);
        }
        document.onChangedOnDisk = () => reload(uri);
        document.onSavePointDropped = () => edits.fire({ document });
        document.onDispose = () => {
          // VS Code closes the document at the old path of a rename when it has no unsaved edits for VS Code, which may be
          // before the document at the new path opens.
          if (movedAway.has(document))
            for (const entry of renamedDocuments.values()) if (entry.document === document) entry.history = document.captureHistory();
          reader.dispose();
          for (const watcher of watchers) watcher.dispose();
          model.autoSave?.dispose();
          if (documents.get(uri.toString()) === model) documents.delete(uri.toString());
        };
        documents.set(uri.toString(), model);
        return document;
      },
      resolveCustomEditor: async (document, panel) => {
        const model = documents.get(document.uri.toString())!;
        try {
          await resolveEditor(model, panel);
        } catch (error) {
          // The unsaved edits of a history still reach VS Code as a change, so that it backs them up and asks to save them.
          const history = restoringHistories.get(document);
          if (history) {
            restoringHistories.delete(document);
            model.restoringHistory = false;
            if (hasUnsavedVersion(history)) edits.fire({ document });
          }
          throw error;
        }
        const history = restoringHistories.get(document);
        if (!history) return;
        restoringHistories.delete(document);
        void (async () => {
          await model.ready.get(panel)!.promise;
          const savedIndex = history.saved ? history.states.indexOf(history.saved) : -1;
          // Mark the save point on VS Code's stack too. This save does not write the file. A history that holds its saved
          // version has no edit before its first version. Without a saved version, the first version is a change that
          // undo does not reverse.
          const start = SlideDocument.historyStart(history);
          const markSavePoint = async () => {
            restoringSavePoint.add(document);
            try {
              await vscode.workspace.save(document.uri);
            } finally {
              restoringSavePoint.delete(document);
            }
          };
          // VS Code shows a document opened from a backup as unsaved until it has edits or saves, also when the backup
          // could not be restored and the document opened from its file. VS Code would save another editor of the file
          // too, and then the document stays unsaved.
          if (savedIndex === start - 1 && start === history.states.length && !otherEditorOpen(document)) await markSavePoint();
          for (let index = start; index < history.states.length; index++) {
            const edit = document.historyEdit(history, index);
            edits.fire(edit ? { document, ...edit } : { document });
            if (index !== savedIndex) continue;
            // Without the save point, VS Code would show the first version as saved, so it shows the document as
            // unsaved until a save instead.
            if (otherEditorOpen(document)) edits.fire({ document });
            else await markSavePoint();
          }
          postFileState(model);
        })()
          .catch(showError)
          .finally(() => {
            model.restoringHistory = false;
            model.autoSave?.changed();
            postFileState(model);
            // A change on disk that the document at the old path had not read yet. A file that did not change is not read
            // again.
            if (document.changedOnDisk) document.onChangedOnDisk();
          });
      },
      saveCustomDocument: async (document, token) => {
        if (restoringSavePoint.has(document)) return;
        const model = documents.get(document.uri.toString())!;
        if (model.panels.size) await requestView(model, "flush");
        await document.save(token);
        postFileState(model);
      },
      saveCustomDocumentAs: async (document, target, token) => {
        const model = documents.get(document.uri.toString())!;
        if (model.panels.size) await requestView(model, "flush");
        await document.saveAs(target, token);
      },
      revertCustomDocument: async (document) => {
        try {
          await document.revert();
          // A revert asked for at the old path of a rename leaves the history taken before it.
          for (const entry of renamedDocuments.values()) if (entry.document === document) delete entry.document;
        } catch (error) {
          // The renamed document has taken over the content.
          if (error instanceof vscode.FileSystemError && error.code === "FileNotFound" && (await document.moved().catch(() => false)))
            return;
          // VS Code reverts a document closed without saving, and closes its editor without waiting for the revert. A
          // document that no tab shows keeps nothing unsaved. The tab closes right after the revert, which is waited for,
          // up to a time that a busy extension host leaves to VS Code.
          const shown = () =>
            vscode.window.tabGroups.all.some((group) =>
              group.tabs.some(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === document.uri.toString()),
            );
          const closed = await new Promise<boolean>((resolve) => {
            if (!shown()) return resolve(true);
            const done = (value: boolean) => {
              clearTimeout(timer);
              listener.dispose();
              resolve(value);
            };
            const timer = setTimeout(() => done(!shown()), 2000);
            const listener = vscode.window.tabGroups.onDidChangeTabs(() => {
              if (!shown()) done(true);
            });
          });
          if (closed) return;
          // VS Code returns to its save point without waiting for the revert, so it is told that the document keeps its
          // unsaved edits, and the reason is shown.
          document.keepEditsAtSavePoint();
          edits.fire({ document });
          showError(
            new Error(`Cannot revert ${document.uri.path.split("/").pop()}: ${error instanceof Error ? error.message : String(error)}`),
          );
          throw error;
        }
        const model = documents.get(document.uri.toString());
        if (model) postFileState(model);
      },
      backupCustomDocument: async (document, backupContext, token) => {
        const model = documents.get(document.uri.toString())!;
        if (model.panels.size) await requestView(model, "flush");
        return document.backup(backupContext.destination, token);
      },
    };
    return provider;
  };
  const projectFiles = {
    read: async (document: vscode.Uri, path: string) => vscode.workspace.fs.readFile(vscode.Uri.joinPath(document, "..", path)),
    write: async (document: vscode.Uri, path: string, bytes: Uint8Array) => {
      const file = vscode.Uri.joinPath(document, "..", path);
      await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(file, ".."));
      await vscode.workspace.fs.writeFile(file, bytes);
    },
    size: async (document: vscode.Uri, path: string) => {
      try {
        return (await vscode.workspace.fs.stat(vscode.Uri.joinPath(document, "..", path))).size;
      } catch (error) {
        if (error instanceof vscode.FileSystemError && error.code === "FileNotFound") return undefined;
        throw error;
      }
    },
  };
  for (const [viewType, format] of [
    ["ptica.archive", () => limitSavedFile(archiveFormat())],
    ["ptica.editor", () => projectFormat(projectFiles)],
  ] as const)
    context.subscriptions.push(
      vscode.window.registerCustomEditorProvider(viewType, slideProvider(format), {
        webviewOptions: { retainContextWhenHidden: true },
        supportsMultipleEditorsPerDocument: false,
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
    await checkOutput(target, ".json", "export to");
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
    await checkOutput(target, ".ptica", "import into");
    await vscode.workspace.fs.writeFile(target, encodeArchive(result));
    const model = await openSlideDocument(target);
    const baseVersion = model.session.editor.version;
    const operations = (await requestView(model, "prepare_imported_tables", model.session.editor.deck)) as Operation[];
    if (operations.length) {
      await assertReady(model);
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
  shownErrors = [];
  return {
    errors: () => [...(shownErrors ?? [])],
    document(uri) {
      const model = documents.get(uri.toString());
      return (
        model && {
          text: encodeProject(model.session.editor.deck),
          dirty: model.document.isDirty,
          reloads: reloads.get(model.document) ?? 0,
          restoring: Boolean(model.restoringHistory),
        }
      );
    },
    viewRequest(uri, method, args) {
      const model = documents.get(uri.toString());
      if (!model) throw new Error(`The document is not open: ${uri.toString()}`);
      return dispatch(model, method, args, viewPanel(model));
    },
    replaceDocument(uri, deck) {
      const model = documents.get(uri.toString());
      if (!model) throw new Error(`The document is not open: ${uri.toString()}`);
      const baseVersion = model.session.editor.version;
      const operations = model.session.ingest(deck);
      if (!operations.length) return;
      model.document.edit(model.session.editor.deck, model.images);
      for (const panel of model.panels)
        void panel.webview.postMessage({
          kind: "patch",
          patch: { baseVersion, version: model.session.editor.version, operations, images: model.transfers.get(panel)!.take(model.images) },
        });
    },
  };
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
/** The errors shown, for the integration tests. */
let shownErrors: string[] | undefined;
function showError(error: unknown): void {
  // Only the message is shown to users, without the name of the error type such as "Error:".
  const message = error instanceof Error ? error.message : String(error);
  shownErrors?.push(message);
  void vscode.window.showErrorMessage(message);
}
function activeModel(): OpenDocument {
  const models = [...documents.values()];
  const model = models.find((m) => [...m.panels].some((p) => p.active)) ?? (models.length === 1 ? models[0] : undefined);
  if (!model) throw new Error("Open the slide document to edit.");
  return model;
}
async function openSlideDocument(uri: vscode.Uri): Promise<OpenDocument> {
  // VS Code opens files with the editors whatever the case of their names.
  const viewType = uri.path.toLowerCase().endsWith(".ptica") ? "ptica.archive" : "ptica.editor";
  await vscode.commands.executeCommand("vscode.openWith", uri, viewType);
  const model = documents.get(uri.toString());
  if (!model) throw toolError("document-open-failed", "Could not open the slide document.");
  return model;
}
function createModel(document: SlideDocument): OpenDocument {
  let model: OpenDocument;
  const session = new DocumentSession(
    document.data.deck,
    async (deck) => {
      document.edit(deck, model.images);
      return true;
    },
    { acceptAsset: (asset) => isStagedImage(model, asset), proposalId: nextProposalId },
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
    decisions: new ProposalDecisions(),
    measure: async (proposal) => {
      const measurement = textMeasurement(proposal);
      return measurement ? ((await requestView(model, "measure", measurement)) as Operation[]) : [];
    },
  };
  return model;
}
/**
 * Draw the images that stand in for custom elements, such as Vega-Lite charts, in an exported file. The images are made
 * for each export and are not added to the document, so edits, undo and saving do not wait for them. The export uses
 * the given version of the document and its images, even if the document is edited while the view draws.
 */
async function prepareExportImages(
  model: OpenDocument,
  deck: Deck,
  documentImages: Readonly<Record<string, Uint8Array>>,
): Promise<{ deck: Deck; images: Record<string, Uint8Array> }> {
  const images: Record<string, Uint8Array> = Object.create(null);
  const missing = customElements(deck).filter((element) => {
    if (!needsCustomSnapshot(element, model.session.editor.extensions)) return false;
    const image = customFallbackImage(element, deck);
    return !(
      image &&
      documentImages[image.assetId] &&
      (element.extension !== VEGA_LITE_ID || element.fallback?.renderer === VEGA_LITE_RENDER_REVISION)
    );
  });
  if (!missing.length) return { deck, images };
  if (!model.panels.size) throw new Error("Open the slide editor to export this document. The editor draws its charts as images.");
  const panel = viewPanel(model);
  // A chart can take seconds to draw, so the time limit grows with the number of charts.
  const response = (await requestView(
    model,
    "prepare_custom",
    { deck, version: model.session.editor.version, images: model.transfers.get(panel)!.take(documentImages) },
    panel,
    VIEW_TIMEOUT_MS * missing.length,
  )) as { deck: Deck; images: Record<string, number[]> };
  const errors = validateDeck(response.deck).filter((diagnostic) => diagnostic.severity === "error");
  if (errors.length) throw new Error("The view returned an invalid document.");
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
  return { deck: response.deck, images };
}
async function assertReady(model: OpenDocument): Promise<void> {
  if (model.restoringHistory) throw toolError("document-busy", "Restoring the history of the document. Retry when restoration completes.");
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
/** Make a panel the active editor, and whether it became one. */
async function activatePanel(panel: vscode.WebviewPanel): Promise<boolean> {
  const active = () => {
    try {
      return panel.active;
    } catch {
      return false;
    }
  };
  if (active()) return true;
  await new Promise<void>((resolve) => {
    const done = () => {
      clearTimeout(timer);
      subscription.dispose();
      resolve();
    };
    const timer = setTimeout(done, 2000);
    const subscription = panel.onDidChangeViewState(() => {
      if (active()) done();
    });
    try {
      panel.reveal(undefined, false);
    } catch {
      done();
    }
  });
  return active();
}
const VIEW_TIMEOUT_MS = 10000;
function requestView(
  model: OpenDocument,
  method: string,
  args?: unknown,
  panel = viewPanel(model),
  timeoutMs = VIEW_TIMEOUT_MS,
): Promise<unknown> {
  const id = ++requestId;
  return new Promise((resolve, reject) => {
    const timeout = setTimeout(() => {
      model.requests.delete(id);
      reject(toolError("editor-timeout", `The editor did not respond to ${method}. Wait briefly and retry.`));
    }, timeoutMs);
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
    // The images object of a version is shared with the versions of the document, so it is not changed.
    const before = model.images;
    const added = Object.assign(Object.create(null), before, images);
    model.images = added;
    try {
      await model.session.apply(input.operations, input.baseVersion);
    } catch (error) {
      if (model.images === added) model.images = before;
      throw error;
    }
    return { version: model.session.editor.version };
  }
  if (method === "undo" || method === "redo") {
    // VS Code runs undo and redo on the active editor, which may be another one by the time the request arrives, so the
    // slides are brought to the front first.
    if (!(await activatePanel(panel ?? viewPanel(model)))) throw new Error(`Show the slides in front to ${method}.`);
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
    if (!target) return false;
    await checkOutput(target, input.name.slice(input.name.lastIndexOf(".")), "save to", true);
    await vscode.workspace.fs.writeFile(target, new Uint8Array(input.data));
    return true;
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
    // A name that changes only in case finds the file itself on a file system that ignores case, but not among the names
    // that its folder lists.
    if (await existsAs(target, source)) throw new Error("A file with this name already exists.");
    const edit = new vscode.WorkspaceEdit();
    edit.renameFile(source, target, { overwrite: false, ignoreIfExists: false });
    try {
      if (!(await vscode.workspace.applyEdit(edit))) throw new Error("Could not rename the file. Check the filename and permissions.");
    } catch (error) {
      renamedDocuments.delete(target.toString());
      stay(model.document);
      // VS Code returns to its save point before it moves the file, without the document, and keeps that when the move
      // fails.
      const document = model.document;
      const tab = vscode.window.tabGroups.all
        .flatMap((group) => group.tabs)
        .find(({ input }) => input instanceof vscode.TabInputCustom && input.uri.toString() === document.uri.toString());
      if (document.isDirty && tab && !tab.isDirty) {
        document.keepEditsAtSavePoint();
        document.onSavePointDropped();
      }
      throw error;
    }
    return name;
  }
  // By its URI, since another editor may be active by the time the view's edits have arrived.
  if (method === "save") return saveThroughVsCode(model.document);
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
  await acceptWithImages(model, imagesFor(model, proposal.preview!), () => model.session.accept(id, model.measure));
  pruneStagedImages(model);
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
  if (kind === "ptica" && model.document.extension === ".ptica" && (await documentAt(target)) === model) {
    if (!(await saveThroughVsCode(model.document))) throw new Error("Could not save the document.");
    return;
  }
  await checkOutput(target, `.${kind}`, "export to");
  let result: { data: Uint8Array; diagnostics: readonly unknown[] };
  if (kind === "pptx") {
    // Export the current version. Edits made while the view draws the charts belong to the next export.
    const deck = model.session.editor.deck;
    const images: Record<string, Uint8Array> = Object.assign(Object.create(null), model.images);
    const prepared = await prepareExportImages(model, deck, images);
    result = exportPptx(model.session.editor.drawingDeck(prepared.deck), {
      extensions: model.session.editor.extensions,
      resolveAsset: (asset) => prepared.images[asset.id] ?? images[asset.id]!,
    });
  } else {
    result = { data: encodeArchive({ deck: model.session.editor.deck, images: model.images }), diagnostics: [] };
  }
  await vscode.workspace.fs.writeFile(target, result.data);
  void vscode.window.showInformationMessage(`Exported ${kind} with ${result.diagnostics.length} diagnostics.`);
}

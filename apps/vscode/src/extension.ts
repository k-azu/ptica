import { randomBytes, randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import type { Deck as StoredDeck } from "@ptica/core";
import { editorFrame } from "@ptica/editor-ui/frame";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, type Deck, type ImageAsset, OperationError } from "@ptica/extension-office/model";
import {
  callHostTool,
  type HostDocument,
  type HostWorkspace,
  hostToolDefinitions,
  type ImportedImage,
  ToolError,
  toolError,
} from "@ptica/host-tools";
import { createDeckTools } from "@ptica/llm-tools";
import type { PreparedCustomDocument } from "@ptica/renderer";
import * as vscode from "vscode";
import { startBridge } from "./bridge.ts";
import { documentExtensions, documentSdk } from "./extensions.ts";
import { collectFailures, log, tellFailure } from "./failures.ts";
import { committedVersion } from "./git-version.ts";
import { readWorkspaceImage } from "./image-source.ts";
import {
  createView,
  type DocumentView,
  documents,
  imagesFor,
  type OpenDocument,
  post,
  postFileState,
  snapshot,
  viewInUse,
} from "./open-documents.ts";
import {
  type ExportedFile,
  type FailedOperation,
  type HostArgs,
  type HostCall,
  type HostMethod,
  type HostResult,
  hostCall,
  hostReceives,
  type PptxExport,
  replyError,
  type ViewArgs,
  type ViewCall,
  type ViewMethod,
  type ViewResult,
  viewResult,
} from "./protocol.ts";
import { setupAI, setupNotice } from "./setup.ts";
import { checkFileSize, encodeArchive } from "./slide-document.ts";
import { files, registerSlideEditor, reloadCount, SLIDE_EDITOR, saveThroughVsCode } from "./slide-editor.ts";
import type { SlideFile } from "./slide-file.ts";
import { fileChoices, generalChoices, keepFileChoice, keepGeneralChoice, keepViewChoicesIn, openPanels } from "./view-choices.ts";
import { applyViewEdit } from "./view-edit.ts";
import { createProjectDocument, documentPath } from "./workspace-documents.ts";

const PTICA_GLOB = "[pP][tT][iI][cC][aA]";
let requestId = 0;
/** What the extension returns only to its integration tests, which VS Code runs in the test mode of extensions. */
export interface PticaTestApi {
  /**
   * The current version of an open document as the JSON text of its stored form, whether it is unsaved, and how many
   * times the extension has finished reading its file again after a change on disk.
   */
  document(uri: vscode.Uri): { text: string; dirty: boolean; reloads: number } | undefined;
  /** Replace the content of an open document with one edit that undo reverses. Its images must be in the document already. */
  replaceDocument(uri: vscode.Uri, deck: Deck): void;
  /** What the extension holds of an open document, weakly, to check that nothing keeps it once its editor is closed. */
  held(uri: vscode.Uri): WeakRef<object> | undefined;
  /** What failed, as the extension told the person, with the reasons. */
  failures(): string[];
  /** Send a request from the slide editor of an open document, as its view does. The request is checked as one from the view. */
  viewRequest(uri: vscode.Uri, method: string, args?: unknown): Promise<unknown>;
}

/**
 * `ptica.autoSave` once saved slide documents by itself. VS Code's own setting does that now, but for the files of all
 * editors, so the person who had it on decides about that. Told once for each place that sets it.
 */
async function tellOfAutoSave({ globalState, workspaceState }: vscode.ExtensionContext): Promise<void> {
  const old = vscode.workspace.getConfiguration("ptica").inspect("autoSave");
  const values = [old?.workspaceFolderValue, old?.workspaceValue, old?.globalValue];
  if (values.find((value) => value !== undefined) !== "afterDelay") return;
  if (vscode.workspace.getConfiguration("files").get("autoSave") !== "off") return;
  const state = old?.globalValue === "afterDelay" ? globalState : workspaceState;
  if (state.get(AUTO_SAVE_TOLD)) return;
  await state.update(AUTO_SAVE_TOLD, true);
  const open = vscode.l10n.t("Open Setting");
  const choice = await vscode.window.showWarningMessage(
    vscode.l10n.t("Slide documents are no longer saved automatically by ptica.autoSave. Set files.autoSave instead."),
    open,
  );
  if (choice === open) await vscode.commands.executeCommand("workbench.action.openSettings", "files.autoSave");
}
const AUTO_SAVE_TOLD = "autoSaveTold";

export async function activate(context: vscode.ExtensionContext): Promise<PticaTestApi | undefined> {
  keepViewChoicesIn(context);
  void tellOfAutoSave(context);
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
              open: Boolean(model?.views.size),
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
      const model = await openForAgent(uri);
      return { document: uri.toString(), version: model.session.editor.version };
    },
    async openDocument(document) {
      const uri = vscode.Uri.parse(document);
      const folder = vscode.workspace.getWorkspaceFolder(uri);
      if (!folder || uri.scheme !== "file") throw toolError("invalid-input", "Specify a document within the workspace.");
      await documentPath(folder.uri.fsPath, uri.fsPath);
      const model = await openForAgent(uri);
      return { document: uri.toString(), version: model.session.editor.version, dirty: model.document.isDirty };
    },
    async document(uri) {
      const model = documents.get(uri);
      if (!model) throw toolError("document-not-open", "Open the target document in the VS Code slide editor.");
      return documentHost(model);
    },
  };
  let bridge: Promise<Awaited<ReturnType<typeof startBridge>>> | undefined;
  const ensureBridge = async () => {
    if (bridge) return bridge;
    if (!vscode.workspace.isTrusted) throw new OperationError("no-project", "Configure AI integration in a trusted project.");
    const roots = (vscode.workspace.workspaceFolders ?? []).filter((f) => f.uri.scheme === "file").map((f) => f.uri.fsPath);
    if (!roots.length) throw new OperationError("no-project", "Open a local or remote project.");
    bridge = startBridge(roots, {
      definitions: () => hostToolDefinitions(reference),
      call: (name, args) => callHostTool(workspace, name, args),
    }).catch((error) => {
      bridge = undefined;
      throw error;
    });
    await bridge;
  };
  context.subscriptions.push(log);
  let settingAI = false;
  const installAI = async () => {
    if (settingAI) {
      void vscode.window.showInformationMessage(vscode.l10n.t("Updating AI integration settings. Wait for the completion notification."));
      return;
    }
    settingAI = true;
    try {
      const folder = vscode.workspace.workspaceFolders?.[0];
      if (folder?.uri.scheme !== "file") throw new OperationError("no-project", "Open the project folder.");
      const result = await setupAI(
        folder.uri.fsPath,
        await readFile(vscode.Uri.joinPath(context.extensionUri, "dist/mcp.cjs").fsPath),
        await readFile(vscode.Uri.joinPath(context.extensionUri, "dist/SKILL.md").fsPath, "utf8"),
      );
      await ensureBridge();
      const notice = setupNotice(result);
      log.info(`Workspace: ${folder.uri.fsPath}\n${notice.details}`);
      const show = vscode.l10n.t("Show details");
      const notification = notice.warning
        ? vscode.window.showWarningMessage(notice.message, show)
        : vscode.window.showInformationMessage(notice.message, show);
      void notification.then((action) => {
        if (action === show) log.show(true);
      });
    } finally {
      settingAI = false;
    }
  };
  let bridgeFailure: string | undefined;
  const resolveEditor = async (file: SlideFile, panel: vscode.WebviewPanel) => {
    const view = createView(panel);
    const { views } = file;
    const { ready, requests } = view;
    // Register disposal before any await so closing the tab early cannot leak panels.
    panel.onDidDispose(() => {
      views.delete(view);
      ready.resolve();
      for (const p of requests.values()) p.reject(toolError("editor-closed", "The editor view closed."));
      requests.clear();
    });
    views.add(view);
    // The slide editor works without AI integration. Each editor that opens tries again, and tells of a reason once.
    if (vscode.workspace.isTrusted && vscode.workspace.workspaceFolders?.length)
      void ensureBridge().catch(async (error: unknown) => {
        const message = error instanceof Error ? error.message : String(error);
        if (message === bridgeFailure) return;
        bridgeFailure = message;
        tellFailure("connect-ai", error, await file.open().catch(() => undefined));
      });
    const focusActiveCanvas = () => {
      if (views.has(view) && panel.active && panel.visible) void post(view, { kind: "focus_canvas" });
    };
    panel.onDidChangeViewState(() => {
      if (panel.active && panel.visible) void ready.promise.then(focusActiveCanvas);
    });
    panel.webview.options = { enableScripts: true, localResourceRoots: [vscode.Uri.joinPath(context.extensionUri, "dist")] };
    const js = panel.webview.asWebviewUri(vscode.Uri.joinPath(context.extensionUri, "dist/webview.js"));
    // A style of the same document, whose CSSOM can be read, so that a PNG export takes only the declarations that apply.
    const css = await readFile(vscode.Uri.joinPath(context.extensionUri, "dist/editor.css").fsPath, "utf8");
    if (!views.has(view)) return;
    // VS Code drops the listener with the panel. A subscription of the extension would keep the document until VS Code ends.
    panel.webview.onDidReceiveMessage(async (received: unknown) => {
      let message: ReturnType<typeof hostReceives>;
      try {
        message = hostReceives(received);
      } catch (error) {
        tellFailure("message", error, file.model);
        return;
      }
      if (message.kind === "reply") {
        const p = requests.get(message.id);
        requests.delete(message.id);
        if (message.error !== undefined) p?.reject(message.code ? toolError(message.code, message.error) : new Error(message.error));
        else p?.resolve(message.value);
        return;
      }
      try {
        const request = hostCall(message);
        if (request.method !== "state" && !Object.hasOwn(fileHandlers, request.method))
          (await file.open()).session.editor.extensions.assertCapabilities(message.extensions);
        const value = await dispatch(file, request, view);
        if (views.has(view)) await post(view, { kind: "reply", id: message.id, value });
        if (request.method === "ready") {
          ready.done = true;
          ready.resolve();
          focusActiveCanvas();
        }
      } catch (error) {
        // The message only, without "Error:", which the view would show twice when it wraps the message again.
        if (views.has(view)) await post(view, { kind: "reply", id: message.id, ...replyError(error) });
      }
    });
    const nonce = randomBytes(16).toString("hex");
    panel.webview.html = `<!doctype html><html lang="ja"><head><meta charset="UTF-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src blob: data:; worker-src blob:; style-src ${panel.webview.cspSource} 'unsafe-inline'; script-src 'nonce-${nonce}';"><style>${css.replace(/<\/style/gi, "<\\/style")}</style></head><body data-view-choices="${attribute(JSON.stringify(generalChoices()))}" data-file-choices="${attribute(JSON.stringify(fileChoices(file.uri)))}"><div id="app">${editorFrame(openPanels(file.uri))}</div><script nonce="${nonce}" src="${js}"></script></body></html>`;
  };
  context.subscriptions.push(...registerSlideEditor({ resolveEditor, settle, idle }));
  const register = (name: string, operation: FailedOperation, run: (...args: unknown[]) => unknown) =>
    context.subscriptions.push(
      vscode.commands.registerCommand(`ptica.${name}`, async (...args: unknown[]) => {
        try {
          return await run(...args);
        } catch (error) {
          tellFailure(operation, error);
        }
      }),
    );
  register("open", "open", async (value?: unknown) => {
    const uri = value instanceof vscode.Uri ? value : undefined;
    const file =
      uri ??
      (await vscode.window.showOpenDialog({ filters: { [vscode.l10n.t("Ptica documents")]: ["ptica"] }, canSelectMany: false }))?.[0];
    if (file) await openForPerson(file);
  });
  register("setupAI", "set-up-ai", installAI);
  register("newDocument", "create", async (value?: unknown) => {
    const folder = vscode.workspace.workspaceFolders?.[0];
    if (!folder) throw new OperationError("no-project", "Open the project folder first.");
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
    if (!owner || uri.scheme !== "file") throw new OperationError("invalid-input", "Create the file inside the workspace.");
    await createProjectDocument(owner.uri.fsPath, uri.fsPath);
    await openForPerson(uri);
    return uri;
  });
  register("createProject", "create-project", async () => {
    const folder = vscode.workspace.workspaceFolders?.[0];
    if (!folder) throw new OperationError("no-project", "Open the project folder first.");
    if (folder.uri.scheme !== "file") throw new OperationError("no-project", "Open a local or remote project.");
    const uri = vscode.Uri.file(await createProjectDocument(folder.uri.fsPath, "slides/presentation.ptica"));
    await installAI();
    await openForPerson(uri);
  });
  const registerExport = (
    name: string,
    operation: "export-pptx" | "export",
    run: (model: OpenDocument, ...args: unknown[]) => Promise<ExportedFile | undefined>,
  ) =>
    register(name, operation, async (...args) => {
      const model = activeModel();
      try {
        const made = await run(model, ...args);
        const view = viewInUse(model);
        if (made && view?.panel.visible) void post(view, { kind: "exported", made });
        return made;
      } catch (error) {
        tellFailure(operation, error, model);
        return undefined;
      }
    });
  const uriOf = (value: unknown) => (value instanceof vscode.Uri ? value : undefined);
  registerExport("exportPptx", "export-pptx", (model, target) => exportPptx(model, uriOf(target)));
  registerExport("exportWith", "export", (model, format, target) =>
    exportOther(model, typeof format === "string" ? format : undefined, uriOf(target)),
  );
  registerExport("exportDocument", "export", (model, target) => exportDocument(model, uriOf(target)));
  register("showKeys", "message", () => {
    for (const { views } of documents.values())
      for (const view of views) if (view.panel.active) void post(view, { kind: "toggle_key_list" });
  });
  register("importPptx", "import-pptx", async (value?: unknown, output?: unknown) => {
    const source =
      value instanceof vscode.Uri
        ? value
        : (await vscode.window.showOpenDialog({ filters: { PowerPoint: ["pptx"] }, canSelectMany: false }))?.[0];
    if (!source) return;
    if ((await vscode.workspace.fs.stat(source)).size > 100 * 1024 * 1024)
      throw new OperationError("limit-exceeded", "Files must be at most 100 MiB.");
    const bytes = await vscode.workspace.fs.readFile(source);
    const result = await vscode.window
      .withProgress({ location: vscode.ProgressLocation.Notification, title: vscode.l10n.t("Importing PPTX") }, async () =>
        documentSdk().importPptx(bytes),
      )
      .then(undefined, (error: unknown) => {
        // The codes name parts of the file format, which all come to the same for a person: a file that is not good.
        if (error instanceof OperationError && error.code !== "limit-exceeded") {
          const { part } = error as OperationError & { part?: string };
          throw new OperationError("not-powerpoint", `${error.message} [${error.code}${part ? ` in ${part}` : ""}]`, { cause: error });
        }
        throw error;
      });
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
      throw new OperationError("document-is-open", `${target.path.split("/").pop()} is open in the slide editor.`);
    await vscode.workspace.fs.writeFile(target, encodeArchive(result));
    const model = await openForPerson(target);
    if (!model) return;
    const baseVersion = model.session.editor.version;
    const operations = await requestView(model, "prepare_imported_tables", model.session.editor.deck);
    if (operations.length) {
      await model.session.apply(operations, baseVersion);
      // Through VS Code, so that its save point follows.
      if (!(await saveThroughVsCode(model.document))) return;
    }
    if (!result.diagnostics.length) {
      void vscode.window.showInformationMessage(vscode.l10n.t("Imported {0} slides.", result.deck.slides.length));
      return;
    }
    const actions = { omitted: "omitted", approximated: "approximated", image: "image fallback", missing: "missing" };
    log.info(
      [
        `Some content in ${source.fsPath} could not be imported faithfully.`,
        ...result.diagnostics.map((d) => `- ${d.message} (${actions[d.action]}, ${d.count} occurrences)`),
      ].join("\n"),
    );
    const choice = await vscode.window.showWarningMessage(
      vscode.l10n.t("Imported {0} slides with {1} types of fidelity issues.", result.deck.slides.length, result.diagnostics.length),
      vscode.l10n.t("Show details"),
    );
    if (choice) log.show(true);
  });
  context.subscriptions.push({
    dispose: () => {
      documents.clear();
      void bridge?.then((server) => server.close()).catch((error: unknown) => log.error(String(error)));
    },
  });
  if (context.extensionMode !== vscode.ExtensionMode.Test) return undefined;
  const failures = collectFailures();
  return {
    failures,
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
    held(uri) {
      const model = documents.get(uri.toString());
      return model && new WeakRef(model);
    },
    async viewRequest(uri, method, args) {
      const file = files.get(uri.toString());
      if (!file) throw new Error(`The document is not open: ${uri.toString()}`);
      return dispatch(file, hostCall({ method, args }), viewOf(file));
    },
    replaceDocument(uri, deck) {
      const model = documents.get(uri.toString());
      if (!model) throw new Error(`The document is not open: ${uri.toString()}`);
      if (model.session.ingest(deck).length) model.document.edit(model.session.editor.deck, model.images);
    },
  };
}
/**
 * host-tools passes versions of the Editor's document, which are in the stored form, with the type of the drawing view of
 * the core.
 */
const stored = (deck: Parameters<HostDocument["layout"]>[0]) => deck as StoredDeck;
/**
 * Makes an open document something the shared MCP layer can draw, measure and import images into. Drawing and
 * measuring go to the editor that shows the document.
 */
function documentHost(model: OpenDocument): HostDocument {
  return {
    session: model.session,
    async settle() {
      await askViews(model, "flush");
    },
    measure: (write) => requestView(model, "measure", write),
    async inspect(deck, slideId, version) {
      const view = viewOf(model);
      const state = { deck: stored(deck), version, images: view.transfer.take({}) };
      return requestView(model, "inspect_slide", { state, slideId, width: 1280 }, view);
    },
    async render(deck, slideId, version, width) {
      const view = viewOf(model);
      const state = { deck: stored(deck), version, images: view.transfer.take(imagesFor(model, deck)) };
      return requestView(model, "render_slide", { state, slideId, width }, view);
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
    stageImage: (path) => stageWorkspaceImage(model, path),
    releaseImage: (id) => releaseStagedImage(model, id),
  };
}
function activeModel(): OpenDocument {
  const models = [...documents.values()];
  const model = models.find(({ views }) => [...views].some(({ panel }) => panel.active)) ?? (models.length === 1 ? models[0] : undefined);
  if (!model) throw new OperationError("no-active-document", "Open the slide document to edit.");
  return model;
}
async function openSlideDocument(uri: vscode.Uri): Promise<OpenDocument> {
  await vscode.commands.executeCommand("vscode.openWith", uri, SLIDE_EDITOR);
  const file = files.get(uri.toString());
  if (!file) throw new Error("VS Code did not open the slide editor.");
  return file.open();
}
const openForAgent = (uri: vscode.Uri): Promise<OpenDocument> =>
  openSlideDocument(uri).catch((error: unknown) => {
    throw toolError("document-open-failed", `Could not open the slide document. ${error instanceof Error ? error.message : String(error)}`);
  });
/** Undefined when the document does not open, which the editor then tells of in its place. */
const openForPerson = (uri: vscode.Uri): Promise<OpenDocument | undefined> =>
  openSlideDocument(uri).catch((error: unknown) => {
    if (files.has(uri.toString())) return undefined;
    throw error;
  });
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
  if (!model.views.size) throw new Error("Open the slide editor to export this document. The editor draws its charts as images.");
  const view = viewOf(model);
  // A chart can take seconds to draw, so the time limit grows with the number of charts.
  const response = await requestView(
    model,
    "prepare_custom",
    { deck, version: model.session.editor.version, images: view.transfer.take(images), ids: [...ids] },
    view,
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
/** Reads an image of the workspace, checks its size in the webview, and keeps it for the write that uses it. */
async function stageWorkspaceImage(model: OpenDocument, path: string): Promise<ImportedImage> {
  const folder = vscode.workspace.getWorkspaceFolder(model.document.uri);
  if (folder?.uri.scheme !== "file") throw toolError("invalid-image", "Specify an image inside the workspace.");
  const bytes = await readWorkspaceImage(folder.uri.fsPath, path);
  const assetId = `image-${randomUUID()}`;
  const view = viewOf(model);
  type Metadata = Pick<ImageAsset, "mimeType" | "pixelWidth" | "pixelHeight">;
  const { vector, png, ...metadata } = await requestView(
    model,
    "decode_image",
    { assetId, images: view.transfer.take({ [assetId]: bytes }) },
    view,
  ).catch((error) => {
    releaseStagedImage(model, assetId);
    // An image the view cannot read, by its format or its SVG content, is an image error. A timeout or another failure of
    // the reply keeps its own kind.
    throw error instanceof ToolError ? error : toolError("invalid-image", error instanceof Error ? error.message : String(error));
  });
  model.stagedImages[assetId] = bytes;
  const asset = (id: string, info: Metadata): ImageAsset => ({ id, kind: "image", uri: `asset:${id}`, ...info });
  if (!vector || !png) return { raster: asset(assetId, metadata) };
  const rasterId = `image-${randomUUID()}`;
  model.stagedImages[rasterId] = png;
  return { raster: asset(rasterId, metadata), vector: asset(assetId, vector) };
}

function releaseStagedImage(model: OpenDocument, id: string): void {
  delete model.stagedImages[id];
  if (model.images[id]) return;
  for (const view of model.views) {
    view.transfer.forget(id);
    void post(view, { kind: "release_image", id });
  }
}

function viewOf(model: Pick<OpenDocument, "views">): DocumentView {
  const view = viewInUse(model);
  if (!view) throw toolError("editor-not-open", "Open the slide editor for measurement using open_document.");
  return view;
}
const VIEW_TIMEOUT_MS = 10000;
function requestView<M extends ViewMethod>(
  model: OpenDocument,
  method: M,
  args: ViewArgs<M>,
  view = viewOf(model),
  timeoutMs = VIEW_TIMEOUT_MS,
): Promise<ViewResult<M>> {
  const id = ++requestId;
  // TypeScript does not relate the arguments of a generic method to the method, so the call takes its type here.
  const call = { method, args } as ViewCall;
  return new Promise((resolve, reject) => {
    const timeout = setTimeout(() => {
      view.requests.delete(id);
      reject(toolError("editor-timeout", `The editor did not respond to ${method}. Wait briefly and retry.`));
    }, timeoutMs);
    view.requests.set(id, {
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
      view.requests.get(id)?.reject(error);
      view.requests.delete(id);
    };
    void view.ready.promise
      .then(() => (view.requests.has(id) ? post(view, { kind: "request", id, ...call }) : false))
      .then(
        (sent) => {
          if (!sent) failed(new Error(`Cannot send the request to the editor (${method}).`));
        },
        (error) => failed(new Error(String(error))),
      );
  });
}
/** Asks every view of a document that has opened it. One that has not has no edits, and may never answer. */
const askViews = <M extends "flush" | "settle" | "idle">(model: OpenDocument, method: M): Promise<ViewResult<M>[]> =>
  Promise.all(
    [...model.views].flatMap((view) =>
      // The three methods take no arguments, which TypeScript does not find out for one of them.
      view.ready.done ? [requestView(model, method, undefined as ViewArgs<M>, view)] : [],
    ),
  );
const settle = async (model: OpenDocument) => void (await askViews(model, "settle"));
const idle = async (model: OpenDocument) => (await askViews(model, "idle")).every(Boolean);
const attribute = (text: string) => text.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
async function dispatch(file: SlideFile, { method, args }: HostCall, view: DocumentView): Promise<unknown> {
  // TypeScript does not relate the arguments in the union of requests to the handler of their method.
  if (Object.hasOwn(fileHandlers, method)) {
    const handle = fileHandlers[method as FileMethod] as (file: SlideFile, args: unknown) => Promise<unknown>;
    return handle(file, args);
  }
  type Handler = (model: OpenDocument, args: unknown, view: DocumentView) => Promise<unknown>;
  const handle = documentHandlers[method as Exclude<HostMethod, FileMethod>] as Handler;
  return handle(await file.open(), args, view);
}
/** The requests of the view that need no document, so that it can tell of one that does not open. */
type FileMethod = "reopen" | "hasGitVersion" | "openGitVersion" | "log" | "showLog";
const fileHandlers: { [M in FileMethod]: (file: SlideFile, args: HostArgs<M>) => Promise<HostResult<M>> } = {
  reopen: async (file) => {
    await file.retry();
    return true;
  },
  hasGitVersion: async ({ uri }) => (await committedVersion(uri)) !== undefined,
  openGitVersion: async (file) => {
    // As unsaved edits, so that the file stays as it is until the person saves.
    file.unsaved = { data: async () => (await committedVersion(file.uri))! };
    await file.retry();
    return true;
  },
  log: async ({ uri }, { what, message, code }) => {
    log.error(`${uri.path.split("/").pop()}: ${what} ${message}${code ? ` [${code}]` : ""}`);
    return true;
  },
  showLog: async () => {
    log.show(true);
    return true;
  },
};
/** The handler of each other request of the view, by its method. */
const documentHandlers: {
  [M in Exclude<HostMethod, FileMethod>]: (model: OpenDocument, args: HostArgs<M>, view: DocumentView) => Promise<HostResult<M>>;
} = {
  ready: async () => true,
  save: async ({ document }) => saveThroughVsCode(document),
  state: async (model, _, view) => snapshot(model, view, true),
  transact: async (model, args, view) => {
    const result = await applyViewEdit(model, args, view);
    view.transfer.remember(args.images);
    return result;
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
    if (!["template.ptica", "template-set.ptica", "slide.png", "slides.pdf", "slides.zip"].includes(name))
      throw new Error("Invalid output data.");
    const target = await vscode.window.showSaveDialog({ defaultUri: vscode.Uri.joinPath(model.document.uri, "..", name) });
    if (target) await vscode.workspace.fs.writeFile(target, data);
    return Boolean(target);
  },
  loadDocumentSource: async (model) => {
    const [uri] =
      (await vscode.window.showOpenDialog({
        title: vscode.l10n.t("Select a presentation to import"),
        canSelectMany: false,
        filters: { Ptica: ["ptica"] },
      })) ?? [];
    if (!uri) return null;
    if (!uri.path.toLowerCase().endsWith(".ptica")) throw new OperationError("unsupported-format", "Select a .ptica file.");
    checkFileSize((await vscode.workspace.fs.stat(uri)).size);
    // The editor of the view checks the document when it takes slides from it.
    const { deck, images } = model.session.sdk.loadDocument(await vscode.workspace.fs.readFile(uri), { validate: false });
    return { deck, images };
  },
  exportPptx: async (model) => (await exportPptx(model)) ?? null,
  exportOther: async (model) => (await exportOther(model)) ?? null,
  keepChoice: async (_, { key, value }) => {
    await keepGeneralChoice(key, value);
    return true;
  },
  keepPlace: async ({ document }, { key, value }) => {
    await keepFileChoice(document.uri, key, value);
    return true;
  },
  changes: async ({ session }) => session.changes.list(),
  compareChange: async ({ session }, { id }) => session.changes.compare(id) ?? null,
  undoLatest: async (model, { version }, { panel }) => {
    if (!panel.active || model.session.editor.version !== version) return false;
    await vscode.commands.executeCommand("undo");
    return true;
  },
  fileContent: async ({ document: { conflict } }, { id }) => {
    const file = conflict?.id === id ? conflict.file : undefined;
    return file ? { deck: stored(file.deck), images: file.images } : null;
  },
  takeFile: async (model, { id }) => {
    const taken = await model.document.takeFile(id);
    postFileState(model);
    // VS Code counts the edit as unsaved until a save, which finds the content in the file already and writes nothing.
    if (taken) await saveThroughVsCode(model.document);
    return taken;
  },
  overwriteFile: async ({ document }, { id }) => {
    document.allowOverwrite(id);
    try {
      return await saveThroughVsCode(document);
    } finally {
      document.allowOverwrite(undefined);
    }
  },
};
/** Where to write a file of another format: beside the document, unless the person or the command names another place. */
async function exportTarget(model: OpenDocument, extension: string, output?: vscode.Uri): Promise<vscode.Uri | undefined> {
  // The file holds what the person has just done in the view.
  await askViews(model, "flush");
  if (output) return output;
  const name = model.document.uri.path
    .split("/")
    .at(-1)!
    .replace(/\.ptica$/i, "");
  return vscode.window.showSaveDialog({
    defaultUri: vscode.Uri.joinPath(model.document.uri, "..", `${name}.${extension}`),
    filters: { [extension]: [extension] },
  });
}
async function exportPptx(model: OpenDocument, output?: vscode.Uri): Promise<PptxExport | undefined> {
  const target = await exportTarget(model, "pptx", output);
  if (!target) return undefined;
  // Export the current version. Edits made while the view draws the charts belong to the next export.
  const { deck } = model.session.editor;
  const images: Record<string, Uint8Array> = Object.assign(Object.create(null), model.images);
  const { data, diagnostics } = await model.session.sdk.exportPptx(deck, images, {
    drawStaticImages: (deck, images, ids) => drawInView(model, deck, images, ids),
  });
  await vscode.workspace.fs.writeFile(target, data);
  return { deck, diagnostics };
}
async function exportDocument(model: OpenDocument, output?: vscode.Uri): Promise<ExportedFile | undefined> {
  const target = await exportTarget(model, "ptica", output);
  if (!target) return undefined;
  if (target.toString() !== model.document.uri.toString())
    await vscode.workspace.fs.writeFile(target, encodeArchive({ deck: model.session.editor.deck, images: model.images }));
  else if (!(await saveThroughVsCode(model.document))) return undefined;
  return { format: DOCUMENT_FORMAT.label };
}
const DOCUMENT_FORMAT = { id: "ptica", label: "Ptica (.ptica)" };
/** Exports to a format by its ID, or to the one that the person picks. */
async function exportOther(model: OpenDocument, id?: string, output?: vscode.Uri): Promise<ExportedFile | undefined> {
  const { sdk, editor } = model.session;
  const formats = [{ id: "pptx", label: "PowerPoint (.pptx)" }, DOCUMENT_FORMAT, ...sdk.exporters];
  const format =
    id === undefined
      ? await vscode.window.showQuickPick(formats, { placeHolder: vscode.l10n.t("Select an output format") })
      : formats.find((item) => item.id === id);
  if (!format) {
    if (id === undefined) return undefined;
    throw new Error(`Unknown output format: ${id}`);
  }
  if (format.id === "pptx") return exportPptx(model, output);
  if (format.id === DOCUMENT_FORMAT.id) return exportDocument(model, output);
  const target = await exportTarget(model, sdk.exporters.find((item) => item.id === format.id)!.extension, output);
  if (!target) return undefined;
  const { data } = await sdk.exportAs(format.id, editor.deck);
  await vscode.workspace.fs.writeFile(target, data);
  return { format: format.label };
}

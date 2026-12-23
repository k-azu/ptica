// In-memory workspace for the evaluation browser. Use the editor host's MCP definitions, dispatch and rendering.

import { getFontChoices } from "@ptica/canvas";
import type { Deck as StoredDeck } from "@ptica/core";
import { createEmptyDeck, type Deck, type ImageAsset, type Operation } from "@ptica/extension-office/model";
import {
  callHostTool,
  DocumentSession,
  type HostDocument,
  type HostWorkspace,
  hostToolDefinitions,
  toolError,
  toolErrorBody,
} from "@ptica/host-tools";
import { createDeckTools } from "@ptica/llm-tools";
import { base64 } from "../../apps/vscode/src/base64.ts";
import { templateDeck } from "../../apps/vscode/src/document-template.ts";
import { vscodeEditorUi } from "../../apps/vscode/src/editor-ui.ts";
import { documentSdk } from "../../apps/vscode/src/extensions.ts";
import { imageMetadata, prepareImage } from "../../apps/vscode/src/mcp-image.ts";
import { inspectView, layoutView, measureView, renderView } from "../../apps/vscode/src/mcp-view.ts";
import { visualIssues } from "./visual.ts";
import type { Workspace } from "./workspace.ts";

const root = "file:///workspace";
const { sdk } = vscodeEditorUi();
/** A relative path inside the workspace in normal form, or undefined for a path outside it. Resolves as the VS Code host does. */
function workspacePath(path: string) {
  if (path.startsWith("/") || path.includes("\0")) return undefined;
  const parts: string[] = [];
  for (const part of path.split("/")) {
    if (part === "" || part === ".") continue;
    if (part !== "..") parts.push(part);
    else if (parts.pop() === undefined) return undefined;
  }
  return parts.length ? parts.join("/") : undefined;
}
function openDeck(deck: Deck, changeId: () => string, files: ReadonlyMap<string, Uint8Array> = new Map()) {
  const assets = new Map<string, string>();
  let imageSequence = 0;
  const session = new DocumentSession(documentSdk(), deck, async () => true, { changeId });
  const host: HostDocument = {
    session,
    settle: async () => {},
    measure: (write) => measureView(write),
    inspect: async (deck, slideId, version) => ({ version, ...(await inspectView(sdk, deck as StoredDeck, slideId)) }),
    async render(deck, slideId, version, width) {
      const bytes = await renderView(sdk, deck as StoredDeck, slideId, width, {
        resolveAssetUrl: (asset: ImageAsset) => {
          const data = assets.get(asset.id);
          return data ? `data:${asset.mimeType};base64,${data}` : asset.uri;
        },
      });
      return { version, mimeType: "image/png", data: base64(bytes) };
    },
    listFonts: async (families) => ({ fonts: await getFontChoices(document, families) }),
    async layout(deck, command) {
      const { operations, images } = await layoutView(deck as StoredDeck, command, session.editor.extensions);
      for (const [id, bytes] of Object.entries(images)) assets.set(id, base64(Uint8Array.from(bytes)));
      return { operations, staged: Object.keys(images) };
    },
    // Read a workspace file and decode it as the VS Code host does, for the write that uses it.
    async stageImage(path) {
      const relative = workspacePath(path);
      if (relative === undefined) throw toolError("invalid-image", "Specify an image inside the workspace.");
      const bytes = files.get(relative);
      if (!bytes) throw toolError("invalid-image", `Image file not found: ${path}`);
      let image: Awaited<ReturnType<typeof prepareImage>>;
      try {
        image = await prepareImage(new File([bytes as Uint8Array<ArrayBuffer>], relative.split("/").at(-1)!), document);
      } catch (error) {
        throw toolError("invalid-image", error instanceof Error ? error.message : String(error));
      }
      const stage = (info: Parameters<typeof imageMetadata>[0], data: Uint8Array): ImageAsset => {
        const id = `image-${++imageSequence}`;
        assets.set(id, base64(data));
        return { id, kind: "image", uri: `asset:${id}`, ...imageMetadata(info) };
      };
      // An SVG keeps the file as its vector asset and a PNG rendering as its raster. Other formats keep the file.
      if (!image.vector) return { raster: stage(image, bytes) };
      return { raster: stage(image, image.bytes), vector: stage(image.vector, bytes) };
    },
    releaseImage: (id) => {
      if (!session.editor.deck.assets.some((asset) => asset.id === id)) assets.delete(id);
    },
  };
  return { host, session };
}
function trial(fixture: Workspace) {
  let sequence = 0;
  const changeId = () => `c${++sequence}`;
  const files = new Map((fixture.images ?? []).map(({ path, data }) => [path, Uint8Array.from(atob(data), (c) => c.charCodeAt(0))]));
  type Doc = { path: string; open: boolean } & ReturnType<typeof openDeck>;
  const docs = new Map<string, Doc>(
    fixture.documents.map(({ path, deck, closed }) => [`${root}/${path}`, { path, open: !closed, ...openDeck(deck, changeId, files) }]),
  );
  const uri = `${root}/${fixture.target}`;
  // The target that the actor is asked to create is its template until it exists.
  const template = fixture.create ? templateDeck(fixture.create) : undefined;
  if (!docs.has(uri) && !template) throw new Error("The workspace lacks its target document.");
  function known(value: string) {
    const doc = docs.get(value);
    if (!doc) throw toolError("document-not-open", "Use a document URI from list_documents.");
    return doc;
  }
  function documentAt(value: string) {
    const doc = known(value);
    if (!doc.open) throw toolError("document-not-open", "Open the target document in the VS Code slide editor.");
    return doc;
  }
  /** The target document, which exists from the start unless the request asks for it to be created. */
  function target() {
    const doc = docs.get(uri);
    if (!doc) throw new Error("The target document has not been created.");
    return doc;
  }
  const workspace: HostWorkspace = {
    reference: createDeckTools(documentSdk().createEditor(documentSdk().storeDocument(createEmptyDeck()))),
    listDocuments: async () => ({
      workspaces: [{ name: "workspace", workspace: root }],
      // A closed document has no editor, so the host reports no version for it.
      documents: Array.from(docs, ([document, d]) => ({
        document,
        path: d.path,
        open: d.open,
        ...(d.open ? { dirty: false, version: d.session.editor.version } : {}),
      })),
    }),
    async openDocument(document) {
      const doc = known(document);
      doc.open = true;
      return { document, version: doc.session.editor.version, dirty: false };
    },
    document: async (document) => documentAt(document).host,
    async createDocument(input) {
      if (input.workspace !== undefined && input.workspace !== root)
        throw toolError("invalid-input", "Specify a workspace from list_documents.");
      if (!input.path.trim() || !/\.ptica$/i.test(input.path) || input.path.includes("\0"))
        throw toolError("invalid-input", "Specify a document path ending in .ptica.");
      const path = workspacePath(input.path);
      if (path === undefined) throw toolError("invalid-input", "Specify a document within the workspace.");
      const document = `${root}/${path}`;
      if (docs.has(document)) throw toolError("document-exists", "A document exists at this path. Use another path or call open_document.");
      const doc: Doc = { path, open: true, ...openDeck(templateDeck(input.template), changeId, files) };
      docs.set(document, doc);
      return { document, version: doc.session.editor.version };
    },
  };
  /** The support notes that an edit would leave, from a dry run on a copy of the document, or null when it fails. */
  async function editedNotes(args: object) {
    // The copy has no change to add to.
    const { changeId: _, ...request } = args as { changeId?: unknown };
    const copy = openDeck(structuredClone(target().session.editor.deck), () => "dry-run");
    const scratch: HostWorkspace = { ...workspace, document: async () => copy.host };
    try {
      await callHostTool(scratch, "edit_deck", { ...request, baseVersion: copy.session.editor.version });
    } catch {
      return null;
    }
    return copy.session.editor.deck.slides.find((s) => s.id === "support")?.notes ?? "";
  }
  return {
    /** The content of the target document. Creating it from its template changes nothing. */
    current: () => docs.get(uri)?.session.editor.deck ?? template!,
    /** The content of every other document by path. */
    others: () => Object.fromEntries(Array.from(docs).flatMap(([at, d]) => (at === uri ? [] : [[d.path, d.session.editor.deck]]))),
    /** The changes of the target document, oldest first, with how many writes each has. */
    changes: () =>
      (docs.get(uri)?.session.changes.list() ?? [])
        .map(({ id }) => ({ id, writes: docs.get(uri)!.session.changes.get(id)!.steps.length }))
        .reverse(),
    version: () => target().session.editor.version,
    visualIssues,
    /** A change that an agent made before the trial. */
    async seed(edits: unknown[]) {
      await callHostTool(workspace, "edit_deck", {
        document: uri,
        baseVersion: target().session.editor.version,
        title: "Support summary",
        edits,
      });
    },
    /** Simulate the person removing the additions on a slide between requests. */
    async removeAdditions(slideId: string) {
      const { session } = target();
      const original = fixture.documents.find((d) => d.path === fixture.target)?.deck.slides.find((s) => s.id === slideId);
      const slide = session.editor.deck.slides.find((s) => s.id === slideId);
      if (!original || !slide) return false;
      const added = slide.elements.filter((el) => !original.elements.some((old) => old.id === el.id));
      if (!added.length) return false;
      await session.apply(
        added.map((el) => ({ type: "deleteElement", elementId: el.id })),
        session.editor.version,
      );
      return true;
    },
    /** The user edits the target document. */
    edit: (operations: Operation[]) => target().session.apply(operations, target().session.editor.version),
    definitions: () => hostToolDefinitions(workspace.reference),
    async call(name: string, args: unknown) {
      try {
        return { ok: true as const, value: await callHostTool(workspace, name, args) };
      } catch (error) {
        return { ok: false as const, error: toolErrorBody(error) };
      }
    },
    // Introduce the race only on a request that would write new notes in this document at its current version. A
    // rejected request does not use it up, and the human edit then conflicts with the request it preempts.
    async humanEdit(args: unknown, note: string) {
      const { session } = target();
      if (
        !args ||
        typeof args !== "object" ||
        !("document" in args) ||
        args.document !== uri ||
        !("baseVersion" in args) ||
        args.baseVersion !== session.editor.version
      )
        return false;
      const notes = session.editor.deck.slides.find((s) => s.id === "support")?.notes ?? "";
      const edited = await editedNotes(args);
      if (edited === null || edited === notes) return false;
      const result = session.editor.transact({
        origin: "human",
        operations: [{ type: "setSlideProps", slideId: "support", props: { notes: `${session.editor.deck.slides[0]!.notes} ${note}` } }],
      });
      if (!result.ok) throw new Error("Could not apply the concurrent edit.");
      return true;
    },
  };
}
declare global {
  interface Window {
    mcpTrial: ReturnType<typeof trial>;
    startMcpTrial: (workspace: Workspace) => void;
  }
}
window.startMcpTrial = (deck) => {
  window.mcpTrial = trial(deck);
};

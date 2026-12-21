// In-memory workspace for the evaluation browser. Use the editor host's MCP definitions, dispatch and rendering.

import { getFontChoices } from "@ptica/canvas";
import type { Deck as StoredDeck } from "@ptica/core";
import { createEmptyDeck, type Deck, type ImageAsset } from "@ptica/extension-office/model";
import {
  callHostTool,
  DocumentSession,
  type HostDocument,
  type HostWorkspace,
  hostToolDefinitions,
  textMeasurement,
  toolError,
  toolErrorBody,
} from "@ptica/host-tools";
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
function openDeck(deck: Deck, proposalId: () => string, files: ReadonlyMap<string, Uint8Array> = new Map()) {
  const assets = new Map<string, string>();
  let imageSequence = 0;
  const session = new DocumentSession(documentSdk(), deck, async () => true, { proposalId, acceptAsset: (asset) => assets.has(asset.id) });
  const measure = async (proposal: Awaited<ReturnType<DocumentSession["prepareProposal"]>>) => {
    const input = textMeasurement(proposal);
    return input ? measureView(input) : [];
  };
  const prepare = (id: string, variant = 0) => session.prepareProposal(id, measure, variant ? { variant } : undefined);
  const host: HostDocument = {
    editor: session.editor,
    tools: session.tools,
    proposal: (id) => session.proposal(id),
    prepareProposal: prepare,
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
    // Read a workspace file and decode it as the VS Code host does, keeping it outside the document until approval.
    async stageImage(path, baseVersion) {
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
      if (baseVersion !== session.editor.version)
        throw toolError("stale-base", "The document changed while reading images. Read it again with read_deck.", {
          version: session.editor.version,
        });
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
      assets.delete(id);
    },
    proposed: async () => {},
  };
  return {
    host,
    session,
    prepare,
    accept: (id: string, selection?: { units?: string[]; comment?: string }) => session.accept(id, measure, selection),
  };
}
function trial(fixture: Workspace) {
  let sequence = 0;
  const proposalId = () => `p${++sequence}`;
  const files = new Map((fixture.images ?? []).map(({ path, data }) => [path, Uint8Array.from(atob(data), (c) => c.charCodeAt(0))]));
  type Doc = { path: string; open: boolean } & ReturnType<typeof openDeck>;
  const docs = new Map<string, Doc>(
    fixture.documents.map(({ path, deck, closed }) => [`${root}/${path}`, { path, open: !closed, ...openDeck(deck, proposalId, files) }]),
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
  const owner = (id: string) => Array.from(docs).find(([, d]) => d.session.tools.proposalStatus(id).status !== "unknown")?.[0];
  const workspace: HostWorkspace = {
    reference: (docs.get(uri) ?? openDeck(template ?? createEmptyDeck(), () => "reference")).session.tools,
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
      const doc: Doc = { path, open: true, ...openDeck(templateDeck(input.template), proposalId, files) };
      docs.set(document, doc);
      return { document, version: doc.session.editor.version };
    },
    proposalDocument: owner,
  };
  /** The support notes that a proposal would leave, from a dry run on a copy of the document, or null when it fails. */
  async function proposedNotes(args: object) {
    // A revision appends its edits to the pending proposal, so its dry run starts from that proposal's preview.
    const { proposalId, ...request } = args as { proposalId?: unknown };
    const { session } = target();
    let deck: Deck = session.editor.deck;
    if (proposalId !== undefined) {
      const pending = session.tools.pending().find((p) => p.id === proposalId)?.proposal.preview;
      if (!pending) return null;
      deck = pending;
    }
    const copy = openDeck(structuredClone(deck), () => "dry-run");
    const scratch: HostWorkspace = { ...workspace, reference: copy.session.tools, document: async () => copy.host };
    try {
      await callHostTool(scratch, "propose_edits", { ...request, baseVersion: copy.session.editor.version });
    } catch {
      return null;
    }
    const preview = copy.session.tools.pending()[0]?.proposal.preview;
    return preview ? (preview.slides.find((s) => s.id === "support")?.notes ?? "") : null;
  }
  return {
    pending: () =>
      docs
        .get(uri)
        ?.session.tools.pending()
        .map((p) => p.id) ?? [],
    targets: (id: string) => owner(id) === uri,
    accept: (id: string) => target().accept(id),
    /** The committed content of each document by path. Creating the target from its template changes nothing. */
    all: () => {
      const decks: Record<string, Deck> = Object.fromEntries(Array.from(docs.values(), (d) => [d.path, d.session.editor.deck]));
      if (template && !(fixture.target in decks)) decks[fixture.target] = template;
      return decks;
    },
    version: () => target().session.editor.version,
    visualIssues,
    async seed(edits: unknown[], label = "Support summary draft") {
      const result = await callHostTool(workspace, "propose_edits", {
        document: uri,
        baseVersion: target().session.editor.version,
        label,
        edits,
      });
      if (!result || typeof result !== "object" || !("proposalId" in result) || typeof result.proposalId !== "string")
        throw new Error("Unable to prepare the pending draft.");
      return result.proposalId;
    },
    follows: (original: string, id: string) => {
      const result = target().session.tools.proposalTarget(original);
      return original !== id && "proposalId" in result && result.proposalId === id;
    },
    definitions: () => hostToolDefinitions(workspace.reference),
    async call(name: string, args: unknown) {
      try {
        return { ok: true as const, value: await callHostTool(workspace, name, args) };
      } catch (error) {
        return { ok: false as const, error: toolErrorBody(error) };
      }
    },
    // Introduce the race only on a request that would propose new notes for this document at its current version. A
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
      const proposed = await proposedNotes(args);
      if (proposed === null || proposed === notes) return false;
      const result = session.editor.transact({
        origin: "human",
        operations: [{ type: "setSlideProps", slideId: "support", props: { notes: `${session.editor.deck.slides[0]!.notes} ${note}` } }],
      });
      if (!result.ok) throw new Error("Could not apply the concurrent edit.");
      return true;
    },
    current: () => docs.get(uri)?.session.editor.deck ?? template!,
    async preview(id: string, variant = 0) {
      const doc = docs.get(uri);
      if (doc?.session.tools.proposalStatus(id).status !== "pending") return null;
      return (await doc.prepare(id, variant)).preview ?? null;
    },
    /** Every proposal still waiting, with its chain, the proposal it builds on, and the document each alternative leaves. */
    async views() {
      const doc = docs.get(uri);
      const views = [];
      for (const pending of doc?.session.tools.pending() ?? []) {
        const applies = doc!.session.tools.proposalStatus(pending.id).status === "pending";
        const variants = [];
        for (const [index, variant] of pending.variants.entries())
          variants.push({ label: variant.label, preview: applies ? ((await doc!.prepare(pending.id, index)).preview ?? null) : null });
        views.push({
          id: pending.id,
          revisions: pending.revisions.map((revision) => revision.id),
          ...(pending.after !== undefined ? { after: pending.after } : {}),
          variants,
        });
      }
      return views;
    },
    /** What the user decided about the proposals that are no longer waiting. */
    outcomes: () => (docs.get(uri)?.session.tools.proposalOutcomes() ?? []).map(({ id, status }) => ({ id, status })),
    /** The user accepts the named parts of a proposal, declines the rest and says why. */
    async acceptUnits(id: string, units: string[], comment: string) {
      const doc = target();
      const keys = doc.session.tools.proposalUnits(id).map((unit) => unit.key);
      const missing = units.filter((unit) => !keys.includes(unit));
      if (missing.length) return [`The proposal has no part for ${missing.join(", ")}. Its parts are ${keys.join(", ")}.`];
      await doc.accept(id, { units, comment });
      return [];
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

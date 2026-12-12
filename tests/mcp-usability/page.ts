// In-memory workspace for the evaluation browser. Use the editor host's MCP definitions, dispatch and rendering.

import { getFontChoices } from "@ptica/canvas";
import type { Deck, ImageAsset } from "@ptica/extension-office/model";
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
import { vscodeEditorUi } from "../../apps/vscode/src/editor-ui.ts";
import { documentSdk } from "../../apps/vscode/src/extensions.ts";
import { inspectView, layoutView, measureView, renderView } from "../../apps/vscode/src/mcp-view.ts";
import { visualIssues } from "./visual.ts";

const root = "file:///workspace";
type Fixture = { target: string; documents: { path: string; deck: Deck }[] };
const { sdk } = vscodeEditorUi();
function openDeck(deck: Deck, proposalId: () => string) {
  const assets = new Map<string, string>();
  const session = new DocumentSession(documentSdk(), deck, async () => true, { proposalId, acceptAsset: (asset) => assets.has(asset.id) });
  const measure = async (proposal: Awaited<ReturnType<DocumentSession["prepareProposal"]>>) => {
    const input = textMeasurement(proposal);
    return input ? measureView(input) : [];
  };
  const prepare = (id: string) => session.prepareProposal(id, measure);
  const host: HostDocument = {
    editor: session.editor,
    tools: session.tools,
    proposal: (id) => session.proposal(id),
    prepareProposal: prepare,
    inspect: async (deck, slideId, version) => ({ version, ...(await inspectView(deck, slideId)) }),
    async render(deck, slideId, version, width) {
      const bytes = await renderView(deck, slideId, width, {
        customRenderers: sdk.customRenderers,
        resolveAssetUrl: (asset: ImageAsset) => {
          const data = assets.get(asset.id);
          return data ? `data:${asset.mimeType};base64,${data}` : asset.uri;
        },
      });
      return { version, mimeType: "image/png", data: base64(bytes) };
    },
    listFonts: async (families) => ({ fonts: await getFontChoices(document, families) }),
    async layout(deck, command) {
      const { operations, images } = await layoutView(deck, command, session.editor.extensions);
      for (const [id, bytes] of Object.entries(images)) assets.set(id, base64(Uint8Array.from(bytes)));
      return { operations, staged: Object.keys(images) };
    },
    stageImage: async () => {
      throw toolError("not-found", "This fixture has no image files.");
    },
    releaseImage: (id) => {
      assets.delete(id);
    },
    proposed: async () => {},
  };
  return { host, session, prepare, accept: (id: string) => session.accept(id, measure) };
}
function trial(fixture: Fixture) {
  let sequence = 0;
  const docs = new Map(fixture.documents.map(({ path, deck }) => [`${root}/${path}`, { path, ...openDeck(deck, () => `p${++sequence}`) }]));
  const uri = `${root}/${fixture.target}`;
  function documentAt(value: string) {
    const doc = docs.get(value);
    if (!doc) throw toolError("document-not-open", "Use a document URI from list_documents.");
    return doc;
  }
  const target = documentAt(uri);
  const session = target.session;
  const owner = (id: string) => Array.from(docs).find(([, d]) => d.session.tools.proposalStatus(id).status !== "unknown")?.[0];
  const workspace: HostWorkspace = {
    reference: session.tools,
    listDocuments: async () => ({
      workspaces: [{ name: "workspace", workspace: root }],
      documents: Array.from(docs, ([document, d]) => ({
        document,
        path: d.path,
        open: true,
        dirty: false,
        version: d.session.editor.version,
      })),
    }),
    openDocument: async (document) => ({ document, version: documentAt(document).session.editor.version, dirty: false }),
    document: async (document) => documentAt(document).host,
    createDocument: async () => {
      throw toolError("unsupported", "This trial edits existing documents.");
    },
    proposalDocument: owner,
  };
  /** The support notes that a proposal would leave, from a dry run on a copy of the document, or null when it fails. */
  async function proposedNotes(args: object) {
    // A revision appends its edits to the pending proposal, so its dry run starts from that proposal's preview.
    const { proposalId, ...request } = args as { proposalId?: unknown };
    let deck = session.editor.deck;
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
    pending: () => session.tools.pending().map((p) => p.id),
    targets: (id: string) => owner(id) === uri,
    accept: (id: string) => target.accept(id),
    all: () => Array.from(docs.values(), (d) => d.session.editor.deck),
    version: () => session.editor.version,
    visualIssues,
    async seed(edits: unknown[]) {
      const result = await callHostTool(workspace, "propose_edits", {
        document: uri,
        baseVersion: session.editor.version,
        label: "Support summary draft",
        edits,
      });
      if (!result || typeof result !== "object" || !("proposalId" in result) || typeof result.proposalId !== "string")
        throw new Error("Unable to prepare the pending draft.");
      return result.proposalId;
    },
    follows: (original: string, id: string) => {
      const result = session.tools.proposalTarget(original);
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
    current: () => session.editor.deck,
    async preview(id: string) {
      if (session.tools.proposalStatus(id).status !== "pending") return null;
      return (await target.prepare(id)).preview ?? null;
    },
  };
}
declare global {
  interface Window {
    mcpTrial: ReturnType<typeof trial>;
    startMcpTrial: (deck: Fixture) => void;
  }
}
window.startMcpTrial = (deck) => {
  window.mcpTrial = trial(deck);
};

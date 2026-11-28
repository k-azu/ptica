// In-memory workspace for the evaluation browser. Use the editor host's MCP definitions, dispatch and rendering.

import { getFontChoices } from "@ptica/canvas";
import type { Deck, ImageAsset } from "@ptica/extension-office/model";
import { base64 } from "../../apps/vscode/src/base64.ts";
import { vscodeEditorUi } from "../../apps/vscode/src/editor-ui.ts";
import { callHostTool, type HostDocument, type HostWorkspace, hostToolDefinitions } from "../../apps/vscode/src/host-tools.ts";
import { inspectView, layoutView, measureView, renderView } from "../../apps/vscode/src/mcp-view.ts";
import { DocumentSession } from "../../apps/vscode/src/session.ts";
import { toolError, toolErrorBody } from "../../apps/vscode/src/tool-error.ts";
import { textMeasurement } from "../../apps/vscode/src/view-data.ts";

const root = "file:///workspace";
const path = "slides/support.ptica.json";
const uri = `${root}/${path}`;
const { sdk } = vscodeEditorUi();
function trial(deck: Deck) {
  const assets = new Map<string, string>();
  const session = new DocumentSession(deck, async () => false, { acceptAsset: (asset) => assets.has(asset.id) });
  const prepare = (id: string) =>
    session.prepareProposal(id, async (proposal) => {
      const input = textMeasurement(proposal);
      return input ? measureView(input) : [];
    });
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
  function checkUri(value: string) {
    if (value !== uri) throw toolError("document-not-open", "Open the fixture document returned by list_documents.");
  }
  const workspace: HostWorkspace = {
    reference: session.tools,
    listDocuments: async () => ({
      workspaces: [{ name: "workspace", workspace: root }],
      documents: [{ document: uri, path, open: true, dirty: false, version: session.editor.version }],
    }),
    openDocument: async (value) => {
      checkUri(value);
      return { document: uri, version: session.editor.version, dirty: false };
    },
    document: async (value) => {
      checkUri(value);
      return host;
    },
    createDocument: async () => {
      throw toolError("unsupported", "This trial uses one existing document.");
    },
    proposalDocument: (id) => (session.tools.proposalStatus(id).status === "unknown" ? undefined : uri),
  };
  return {
    definitions: () => hostToolDefinitions(workspace.reference),
    async call(name: string, args: unknown) {
      try {
        return { ok: true as const, value: await callHostTool(workspace, name, args) };
      } catch (error) {
        return { ok: false as const, error: toolErrorBody(error) };
      }
    },
    // Introduce the race only on a request for this document at its current version.
    humanEdit(args: unknown, note: string) {
      if (
        !args ||
        typeof args !== "object" ||
        !("document" in args) ||
        args.document !== uri ||
        !("baseVersion" in args) ||
        args.baseVersion !== session.editor.version
      )
        return false;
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
      return (await prepare(id)).preview ?? null;
    },
  };
}
declare global {
  interface Window {
    mcpTrial: ReturnType<typeof trial>;
    startMcpTrial: (deck: Deck) => void;
  }
}
window.startMcpTrial = (deck) => {
  window.mcpTrial = trial(deck);
};

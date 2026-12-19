import type { Deck as StoredDeck } from "@ptica/core";
import { callHostTool, DocumentSession, type HostDocument, type HostWorkspace, textMeasurement, toolErrorBody } from "@ptica/host-tools";
import { vscodeEditorUi } from "../../apps/vscode/src/editor-ui.ts";
import { documentSdk } from "../../apps/vscode/src/extensions.ts";
import { inspectView, layoutView, measureView } from "../../apps/vscode/src/mcp-view.ts";
import type { ExtensionRegistry } from "../../packages/extension-office/src/app-api.ts";
import type { Deck } from "../../packages/extension-office/src/model.ts";

const uri = "file:///workspace/deck.ptica";
const unsupported = (): never => {
  throw new Error("Unexpected call in the text layout fixture");
};
const { sdk } = vscodeEditorUi();
let workspace: HostWorkspace;

const layoutHost = {
  async init(deck: Deck) {
    await document.fonts.ready;
    const session = new DocumentSession(documentSdk(), deck, async () => true);
    const host: HostDocument = {
      editor: session.editor,
      tools: session.tools,
      proposal: (id) => session.proposal(id),
      prepareProposal: (id) =>
        session.prepareProposal(id, async (proposal) => {
          const measurement = textMeasurement(proposal);
          return measurement ? measureView(measurement) : [];
        }),
      inspect: async (value, slideId, version) => ({ version, ...(await inspectView(sdk, value as StoredDeck, slideId)) }),
      layout: async (value, command) => {
        const { operations, images } = await layoutView(value as StoredDeck, command, sdk.extensions as unknown as ExtensionRegistry);
        return { operations, staged: Object.keys(images) };
      },
      render: unsupported,
      listFonts: unsupported,
      stageImage: unsupported,
      releaseImage: unsupported,
      proposed: async () => {},
    };
    workspace = {
      reference: host.tools,
      listDocuments: unsupported,
      createDocument: unsupported,
      openDocument: unsupported,
      document: async (requested) => (requested === uri ? host : unsupported()),
      proposalDocument: (id) => (host.tools.proposalStatus(id).status === "unknown" ? undefined : uri),
    };
  },
  async call(name: string, args: Record<string, unknown>) {
    try {
      return { ok: true as const, value: await callHostTool(workspace, name, args) };
    } catch (error) {
      return { ok: false as const, error: toolErrorBody(error) };
    }
  },
};
export type LayoutHost = typeof layoutHost;
Object.assign(globalThis, { layoutHost });

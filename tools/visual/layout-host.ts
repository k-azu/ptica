import { vscodeEditorUi } from "../../apps/vscode/src/editor-ui.ts";
import { callHostTool, type HostDocument, type HostWorkspace } from "../../apps/vscode/src/host-tools.ts";
import { inspectView, layoutView, measureView } from "../../apps/vscode/src/mcp-view.ts";
import { DocumentSession } from "../../apps/vscode/src/session.ts";
import { toolErrorBody } from "../../apps/vscode/src/tool-error.ts";
import { textMeasurement } from "../../apps/vscode/src/view-data.ts";
import type { Deck, ExtensionRegistry } from "../../packages/extension-office/src/model.ts";

const uri = "file:///workspace/deck.cupptx.json";
const unsupported = (): never => {
  throw new Error("Unexpected call in the text layout fixture");
};
const { sdk } = vscodeEditorUi();
let workspace: HostWorkspace;

const layoutHost = {
  async init(deck: Deck) {
    await document.fonts.ready;
    const session = new DocumentSession(deck, async () => true);
    const host: HostDocument = {
      editor: session.editor,
      tools: session.tools,
      proposal: (id) => session.proposal(id),
      prepareProposal: (id) =>
        session.prepareProposal(id, async (proposal) => {
          const measurement = textMeasurement(proposal);
          return measurement ? measureView(measurement) : [];
        }),
      inspect: async (value, slideId, version) => ({ version, ...(await inspectView(value, slideId)) }),
      layout: async (value, command) => {
        const { operations, images } = await layoutView(value, command, sdk.extensions as unknown as ExtensionRegistry);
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

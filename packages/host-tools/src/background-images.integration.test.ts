// @vitest-environment happy-dom
// render_slide and inspect_slide send the host a document with only the slides to draw and the images they use. The
// host here checks and draws that document with the SDK, as the PNG rendering of the VS Code webview does, and returns
// the images that the drawing shows.
import { OperationError, type Deck as StoredDeck } from "@ptica/core";
import { createEmptyDeck, createFrame, createImage, createSlide, type ImageAsset } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, it } from "vitest";
import { callHostTool, DocumentSession, type HostDocument, type HostWorkspace } from "./index.ts";

const sdk = createRenderSdk(officeRenderExtension);
const DOCUMENT = "file:///workspace/deck.ptica";
const url = (id: string) => `https://example.com/${id}.png`;
const image = (id: string): ImageAsset => ({ id, kind: "image", mimeType: "image/png", uri: url(id), pixelWidth: 16, pixelHeight: 9 });
const background = (assetId: string) => ({ kind: "image" as const, assetId, crop: { left: 0, top: 0, right: 0, bottom: 0 } });

/** The URLs of the images that the drawing of the slide shows. */
function draw(view: StoredDeck, slideId: string): string {
  const options = sdk.renderOptions({ document, width: 320, resolveAssetUrl: (asset) => asset.uri });
  const errors = options.validateDocument!(sdk.drawingDocument(view)).filter((d) => d.severity === "error");
  if (errors.length) throw new OperationError("invalid-document", errors.map((e) => e.message).join(" / "));
  const slide = sdk.renderSlide(view, slideId, options);
  try {
    return [...new Set(slide.element.outerHTML.match(/https:\/\/example\.com\/[\w-]+\.png/g))].join(" ");
  } finally {
    slide.dispose();
  }
}

function workspace(deck: ReturnType<typeof createEmptyDeck>): HostWorkspace {
  const session = new DocumentSession(sdk, deck, async () => true);
  const host: HostDocument = {
    editor: session.editor,
    tools: session.tools,
    proposal: (id) => session.proposal(id),
    prepareProposal: (id) => session.prepareProposal(id),
    // The host receives the document of the editor, which is in the stored form, as the VS Code webview does.
    inspect: async (view, slideId) => ({ issues: [], images: draw(view as StoredDeck, slideId) }),
    render: async (view, slideId) => ({ mimeType: "text/plain", data: draw(view as StoredDeck, slideId) }),
    listFonts: async () => ({}),
    layout: async () => ({ operations: [], staged: [] }),
    stageImage: async (path) => {
      throw new Error(`Unused: ${path}`);
    },
    releaseImage: () => {},
    proposed: async () => {},
  };
  return {
    reference: session.tools,
    listDocuments: async () => ({ documents: [{ document: DOCUMENT }] }),
    createDocument: async (input) => input,
    openDocument: async (document) => ({ document }),
    document: async () => host,
    proposalDocument: () => undefined,
  };
}

it("sends the background images of the slide, of the layouts and of the masters to the host", async () => {
  const deck = createEmptyDeck();
  deck.assets.push(image("slide-background"), image("picture-image"), image("master-background"), image("layout-background"));
  const solid = createSlide("solid").background;
  deck.masters = [{ id: "m", name: "Master", theme: deck.theme, background: background("master-background"), elements: [] }];
  deck.masterLayouts = [
    { id: "plain", name: "Plain", masterId: "m", background: solid, elements: [] },
    { id: "pictured", name: "Pictured", masterId: "m", background: background("layout-background"), elements: [] },
  ];
  deck.slides.push(
    { ...createSlide("own"), background: background("slide-background") },
    createSlide("picture", [createImage("photo", "picture-image", createFrame(0, 0, 1000000, 1000000))]),
    // A slide with a background of its own, on a design whose master and other layout have image backgrounds.
    { ...createSlide("on-plain"), masterLayoutId: "plain" },
  );
  const host = workspace(deck);
  const view = (name: string, slideId: string) => callHostTool(host, name, { document: DOCUMENT, slideId });

  expect(await view("render_slide", "own")).toMatchObject({ data: url("slide-background") });
  expect(await view("render_slide", "picture")).toMatchObject({ data: url("picture-image") });
  expect(await view("render_slide", "on-plain")).toMatchObject({ data: "" });
  expect(await view("inspect_slide", "on-plain")).toMatchObject({ issues: [], images: "" });
});

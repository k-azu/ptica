// A host without a DOM, such as an MCP server or the extension host of VS Code, assembles the SDK of @ptica/sdk. It
// opens, saves and exports documents without rendering code.

import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/core";
import { officeExtension } from "@ptica/extension-office";
import { sampleVegaLiteSpec, VEGA_LITE_ID, vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createSlideSdk } from "@ptica/sdk";
import { build } from "esbuild";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";

const sdk = createSlideSdk(officeExtension, vegaLiteExtension);

function document() {
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 3000000, 2000000);
  const chart = sdk.extensions.createElement(VEGA_LITE_ID, "vega", { spec: sampleVegaLiteSpec }, frame);
  deck.slides.push(createSlide("s", [createShape("box", "rect", frame), chart]));
  const view = sdk.drawingDocument(deck);
  view.slides[0]!.background = {
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: "112233" } },
      { position: 100000, color: { kind: "rgb", value: "CCDDEE" } },
    ],
  };
  return view;
}

it("bundles no rendering code with createSlideSdk and the Office extension", async () => {
  const result = await build({
    stdin: {
      resolveDir: process.cwd(),
      contents: 'export { createSlideSdk } from "@ptica/sdk"; export { officeExtension } from "@ptica/extension-office";',
    },
    bundle: true,
    format: "esm",
    platform: "node",
    metafile: true,
    write: false,
    logLevel: "silent",
  });
  const inputs = Object.keys(result.metafile.inputs);
  expect(inputs.some((path) => path.startsWith("packages/document/"))).toBe(true);
  expect(inputs.filter((path) => /^packages\/(?:renderer|canvas|interaction|text-editor|editor-ui)\//.test(path))).toEqual([]);
});

it("saves the drawing form as the stored form and opens the file again", () => {
  const view = document();
  const stored = sdk.storeDocument(view);
  const loaded = sdk.loadDocument(sdk.saveDocument(view, {}));
  expect(loaded.deck).toEqual(stored);
  expect(sdk.drawingDocument(loaded.deck).slides[0]!.background).toEqual(view.slides[0]!.background);
  expect(sdk.createEditor(loaded.deck).deck.slides[0]!.elements.map((el) => el.id)).toEqual(["box", "vega"]);
});

it("exports a PPTX and writes a chart that it cannot draw as unsupported, with a warning", async () => {
  const { data, diagnostics } = await sdk.exportPptx(sdk.storeDocument(document()));
  expect(diagnostics).toContainEqual(
    expect.objectContaining({ severity: "warning", code: "custom-element-unsupported", path: ["slides", 0, "elements", 1] }),
  );
  const slide = strFromU8(unzipSync(data)["ppt/slides/slide1.xml"]!);
  expect(slide).toContain(VEGA_LITE_ID);
  expect(slide).toContain("<a:gradFill");
  expect(sdk.importPptx(data).deck.slides[0]!.elements).toHaveLength(2);
});

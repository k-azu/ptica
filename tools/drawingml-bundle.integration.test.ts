import { resolve } from "node:path";
import { build } from "esbuild";
import { expect, it } from "vitest";

it("DrawingMLの計算だけを組み込むブラウザに文書Core・TypeBoxの実装を配布しない", async () => {
  const result = await build({
    stdin: {
      contents: [
        'export {createFrame, points, resolveColor} from "@ptica/drawingml";',
        'export {presetOutline,geometryGuideValues} from "@ptica/drawingml/geometry";',
        'export {chartFromTsv} from "@ptica/drawingml/chart";',
        'export {smartArtCompositeFrames} from "@ptica/drawingml/diagram";',
      ].join("\n"),
      resolveDir: resolve("packages/core"),
    },
    platform: "browser",
    format: "esm",
    bundle: true,
    write: false,
    metafile: true,
  });
  const inputs = Object.entries(Object.values(result.metafile.outputs)[0]!.inputs)
    .filter(([, input]) => input.bytesInOutput > 0)
    .map(([path]) => path);
  expect(inputs.some((path) => path.includes("packages/drawingml/src/"))).toBe(true);
  expect(inputs.filter((path) => path.includes("packages/core/src/") || path.includes("/typebox/"))).toEqual([]);
});

it("基本編集の配布物にネイティブグラフ・SmartArtのコードを同梱しない", async () => {
  const result = await build({
    stdin: { contents: 'export { Editor, createEmptyDeck } from "@ptica/core";', resolveDir: resolve("packages/core") },
    platform: "browser",
    format: "esm",
    bundle: true,
    write: false,
    metafile: true,
  });
  const inputs = Object.entries(Object.values(result.metafile.outputs)[0]!.inputs)
    .filter(([, input]) => input.bytesInOutput > 0)
    .map(([path]) => path);
  expect(inputs.some((path) => path.endsWith("/core/src/editor.ts"))).toBe(true);
  expect(inputs.filter((path) => path.endsWith("/preset-data.ts"))).toEqual([]);
  expect(inputs.filter((path) => /packages\/(?:extension-(?:chart|smartart)\/|drawingml\/src\/(?:chart|diagram|venn))/.test(path))).toEqual(
    [],
  );
});

it("基本の描画・PPTX入出力はOfficeのグラフ・図解拡張を配布しない", async () => {
  const result = await build({
    stdin: {
      contents: 'export { importPptx, exportPptx } from "@ptica/ooxml"; export {renderSlide} from "@ptica/renderer";',
      resolveDir: resolve("packages/extension-bar-chart"),
    },
    platform: "browser",
    format: "esm",
    bundle: true,
    write: false,
    metafile: true,
  });
  const inputs = Object.entries(Object.values(result.metafile.outputs)[0]!.inputs)
    .filter(([, input]) => input.bytesInOutput > 0)
    .map(([path]) => path);
  expect(inputs.some((path) => path.endsWith("/ooxml/src/slide.ts"))).toBe(true);
  expect(
    inputs.filter(
      (path) => path.includes("/extension-chart/") || path.includes("/extension-smartart/") || path.endsWith("/ooxml/src/office.ts"),
    ),
  ).toEqual([]);
});

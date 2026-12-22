import { expect, it } from "vitest";
import { imagePaths, originalEditPositions, withImportedImages } from "./image-paths.ts";

it("編集案の画像のpathを集め、取り込んだassetIdへ置き換えて登録を先頭に置く", () => {
  const edits = [
    { type: "deleteElement", elementId: "old" },
    {
      type: "addContent",
      slideId: "s",
      content: { type: "image", id: "a", path: "shots/a.png", crop: { x: 0, y: 0, width: 10, height: 10 }, width: 100 },
    },
    {
      type: "composeSlide",
      id: "s2",
      layout: {
        type: "rows",
        children: [
          { type: "image", id: "b", path: "shots/b.png" },
          { type: "image", id: "c", path: "shots/a.png" },
        ],
      },
    },
  ];
  expect(imagePaths(edits)).toEqual(["shots/a.png", "shots/b.png"]);
  const asset = (id: string) => ({
    id,
    kind: "image" as const,
    uri: `asset:${id}`,
    mimeType: "image/png" as const,
    pixelWidth: 10,
    pixelHeight: 10,
  });
  const assets = new Map([
    ["shots/a.png", { raster: asset("ia") }],
    ["shots/b.png", { raster: asset("ib") }],
  ]);
  const result = withImportedImages(edits, assets, 3);
  expect(result.slice(0, 2)).toEqual([
    { type: "insertAsset", index: 3, asset: asset("ia") },
    { type: "insertAsset", index: 4, asset: asset("ib") },
  ]);
  expect(JSON.stringify(result)).not.toContain("path");
  expect((result[3] as { content: { assetId: string; crop: unknown } }).content).toMatchObject({ assetId: "ia", crop: { width: 10 } });
  expect(() => imagePaths([{ type: "addContent", content: { type: "image", path: "x.png", assetId: "y" } }])).toThrow("exactly one");
  // An image registered elsewhere in the proposal, such as in the edits every alternative shares, is only replaced here.
  expect(withImportedImages([edits[1]], assets, 3, ["shots/b.png"])).toEqual([
    { type: "insertAsset", index: 3, asset: asset("ib") },
    {
      type: "addContent",
      slideId: "s",
      content: { type: "image", id: "a", assetId: "ia", crop: { x: 0, y: 0, width: 10, height: 10 }, width: 100 },
    },
  ]);
});

it("メタデータと独自要素の入力を画像として取り込まない", () => {
  const opaque = { type: "image", path: "app/preview.png" };
  const custom = { type: "custom", id: "plot", input: { children: [opaque] } };
  const edits = [
    { type: "setMetadata", target: { kind: "deck" }, metadata: { preview: opaque } },
    { type: "addContent", content: custom },
    { type: "composeSlide", layout: { type: "grid", children: [custom] } },
  ];
  expect(imagePaths(edits)).toEqual([]);
  expect(withImportedImages(edits, new Map(), 0)).toEqual(edits);
  expect(imagePaths([{ type: "addDesignContent", designId: "master", content: opaque }])).toEqual([opaque.path]);
});

it("先頭に足した画像の登録の分だけ誤りの位置を戻し、登録自体の誤りは取り込んだ画像の誤りとして示す", () => {
  expect(
    originalEditPositions(
      {
        error: "Cannot apply edits[3]: Element not found (edits[3])",
        index: 3,
        diagnostics: [{ path: ["edits", 3, "dx"] }, { path: ["label"] }],
      },
      { common: 2 },
    ),
  ).toEqual({
    error: "Cannot apply edits[1]: Element not found (edits[1])",
    index: 1,
    diagnostics: [{ path: ["edits", 1, "dx"] }, { path: ["label"] }],
  });
  expect(originalEditPositions({ error: "Cannot apply edits[0]", index: 0, diagnostics: [{ path: ["edits", 1] }] }, { common: 2 })).toEqual(
    {
      error: "Cannot apply Register imported image",
      diagnostics: [{ path: [] }],
    },
  );
  const body = { error: "Cannot apply edits[0]", index: 0 };
  expect(originalEditPositions(body, { common: 0 })).toBe(body);
});

it("points an error inside an alternative back to the position of the edit that alternative sent", () => {
  // The common edits took one registration and the second alternative two, so its index counts both.
  const added = { common: 1, variants: [0, 2] };
  expect(
    originalEditPositions(
      {
        error: "Cannot apply variants[1].edits[2]: Element not found",
        index: 4,
        diagnostics: [{ path: ["variants", 1, "edits", 2, "dx"] }, { path: ["edits", 1] }],
      },
      added,
    ),
  ).toEqual({
    error: "Cannot apply variants[1].edits[0]: Element not found",
    index: 1,
    diagnostics: [{ path: ["variants", 1, "edits", 0, "dx"] }, { path: ["edits", 0] }],
  });
  // An error in a registration of an alternative names the image instead of an edit the AI sent.
  expect(originalEditPositions({ error: "Cannot apply variants[1].edits[1]: Duplicate", index: 3 }, added)).toEqual({
    error: "Cannot apply Register imported image: Duplicate",
  });
  // An alternative that imported nothing keeps its own positions, after the registration of the common edits.
  expect(originalEditPositions({ error: "Cannot apply variants[0].edits[0]", index: 2 }, added)).toEqual({
    error: "Cannot apply variants[0].edits[0]",
    index: 1,
  });
});

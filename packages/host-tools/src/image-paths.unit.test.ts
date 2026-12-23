import { expect, it } from "vitest";
import { imagePaths, withAssetIds } from "./image-paths.ts";

it("collects the image paths of the edits and replaces each with the assetId of its image", () => {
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
  const result = withAssetIds(edits, assets);
  expect(result).toHaveLength(3);
  expect(JSON.stringify(result)).not.toContain("path");
  expect(result[1]).toEqual({
    type: "addContent",
    slideId: "s",
    content: { type: "image", id: "a", assetId: "ia", crop: { x: 0, y: 0, width: 10, height: 10 }, width: 100 },
  });
  expect(() => imagePaths([{ type: "addContent", content: { type: "image", path: "x.png", assetId: "y" } }])).toThrow("exactly one");
});

it("takes no image from metadata or from the input of a custom element", () => {
  const opaque = { type: "image", path: "app/preview.png" };
  const custom = { type: "custom", id: "plot", input: { children: [opaque] } };
  const edits = [
    { type: "setMetadata", target: { kind: "deck" }, metadata: { preview: opaque } },
    { type: "addContent", content: custom },
    { type: "composeSlide", layout: { type: "grid", children: [custom] } },
  ];
  expect(imagePaths(edits)).toEqual([]);
  expect(withAssetIds(edits, new Map())).toEqual(edits);
  expect(imagePaths([{ type: "addDesignContent", designId: "master", content: opaque }])).toEqual([opaque.path]);
});

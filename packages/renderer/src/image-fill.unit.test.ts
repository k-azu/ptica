import type { Fill } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { imageFillTile } from "./image-fill.ts";

const fill: Extract<Fill, { kind: "image" }> = {
  kind: "image",
  assetId: "image",
  crop: { left: 0, top: 0, right: 0, bottom: 0 },
  alpha: 47000,
  tile: { x: -9525, y: 19050, scaleX: 50000, scaleY: 200000, alignment: "br", flip: "none" },
};
it("図形の大きさによらず画像の画素数と倍率でタイルを反復し、原点と透明度を保持する", () => {
  const tile = imageFillTile(fill, "data:image/png;base64,AAAA", { pixelWidth: 40, pixelHeight: 30 }, 200, 100, 1);
  expect(tile).toMatchObject({ width: 20, height: 60, x: 179, y: 42 });
  expect(tile.svg).toContain('opacity="0.47"');
  const zoom = imageFillTile(fill, "image", { pixelWidth: 40, pixelHeight: 30 }, 400, 200, 2);
  expect(zoom).toMatchObject({ width: 40, height: 120, x: 358, y: 84 });
});
it.each(["x", "y", "xy"] as const)("反転指定%sでは交互に鏡像のタイルを置く", (flip) => {
  const tile = imageFillTile({ ...fill, tile: { ...fill.tile!, flip } }, 'a"<&', { pixelWidth: 40, pixelHeight: 30 }, 200, 100, 1);
  expect(tile.width).toBe(flip.includes("x") ? 40 : 20);
  expect(tile.height).toBe(flip.includes("y") ? 120 : 60);
  expect(tile.svg).toContain('href="a&quot;&lt;&amp;"');
  expect(tile.svg).toContain(flip.includes("x") ? "scale(-1 1)" : "scale(1 -1)");
});

it("returns an empty SVG without NaN or Infinity when image crop reaches 100%", () => {
  const tile = imageFillTile(
    { ...fill, crop: { left: 50000, right: 50000, top: 0, bottom: 0 } },
    "data:image/png;base64,AAAA",
    { pixelWidth: 40, pixelHeight: 30 },
    200,
    100,
    1,
  );
  expect(tile).toEqual({
    svg: '<svg xmlns="http://www.w3.org/2000/svg" width="0" height="0" viewBox="0 0 0 0"></svg>',
    x: 0,
    y: 0,
    width: 0,
    height: 0,
  });
});

import {
  createEmptyDeck,
  createFrame,
  createImage,
  createShape,
  createSlide,
  type Fill,
  type ShapeElement,
  validateDeck,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { images } from "../examples/sample-deck.ts";

it.each(["none", "x", "y", "xy"] as const)("画像タイルの原本属性・透明度を保持する: %s", async (flip) => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "image", kind: "image", mimeType: "image/png", uri: "asset:image", pixelWidth: 64, pixelHeight: 64 });
  deck.slides.push(
    createSlide("s", [
      createShape("shape", "rect", createFrame(0, 0, 3000000, 2000000), {
        fill: { kind: "image", assetId: "image", crop: { left: 0, top: 0, right: 0, bottom: 0 } },
      }),
    ]),
  );
  // 出力実装に依存しない属性で原本を構成し、未知属性を削って合格させない。
  const parts = (await exportPptxParts(deck, { resolveAsset: () => images.gradient! })).data;
  const xml = String(parts.get("ppt/slides/slide1.xml"))
    .replace(
      /<a:blip r:embed="([^"]+)"[^>]*>(.*?)<\/a:blip>|<a:blip r:embed="([^"]+)"\/>/,
      (_, id, _body, selfId) => `<a:blip r:embed="${id ?? selfId}"><a:alphaModFix amt="47000"/></a:blip>`,
    )
    .replace("<a:stretch><a:fillRect/></a:stretch>", `<a:tile tx="-9525" ty="19050" sx="50000" sy="200000" flip="${flip}" algn="br"/>`);
  parts.set("ppt/slides/slide1.xml", xml);
  const original = zipSync(
    Object.fromEntries([...parts].map(([path, bytes]) => [path, typeof bytes === "string" ? strToU8(bytes) : bytes])),
  );
  const imported = importPptx(original);
  const fill = (imported.deck.slides[0]!.elements[0] as ShapeElement).fill as Extract<Fill, { kind: "image" }>;
  expect(fill).toMatchObject({ alpha: 47000, tile: { x: -9525, y: 19050, scaleX: 50000, scaleY: 200000, flip, alignment: "br" } });
  expect(imported.diagnostics).toEqual([]);
  expect(validateDeck(imported.deck)).toEqual([]);
  expect(loadDocument(officeSdk.saveDocument(imported.deck, imported.images)).deck).toEqual(imported.deck);
  const result = await exportPptx(imported.deck, { resolveAsset: (asset) => imported.images[asset.id]! });
  const again = importPptx(result.data);
  expect((again.deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual(fill);
  expect(again.diagnostics).toEqual([]);
});

it("reports the opacity of a picture, which a document cannot hold", async () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "image", kind: "image", mimeType: "image/png", uri: "asset:image", pixelWidth: 64, pixelHeight: 64 });
  deck.slides.push(createSlide("s", [createImage("picture", "image", createFrame(0, 0, 3000000, 2000000))]));
  const parts = (await exportPptxParts(deck, { resolveAsset: () => images.gradient! })).data;
  const path = "ppt/slides/slide1.xml";
  const plain = String(parts.get(path));
  parts.set(path, plain.replace(/<a:blip (r:embed="[^"]+")\/>/, '<a:blip $1><a:alphaModFix amt="47000"/></a:blip>'));
  expect(parts.get(path)).not.toBe(plain);
  const imported = importPptx(
    zipSync(Object.fromEntries([...parts].map(([path, bytes]) => [path, typeof bytes === "string" ? strToU8(bytes) : bytes]))),
  );
  expect(imported.deck.slides[0]!.elements).toMatchObject([{ type: "image" }]);
  expect(imported.diagnostics).toMatchObject([{ code: "unsupported-image-effect", severity: "warning" }]);
});

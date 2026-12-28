// 枠・切り取り・反転・回転・結合表をWindows PowerPoint desktopで比較する。

import { imagePlacement } from "@ptica/core/engine";
import {
  createFrame,
  createImage,
  createSlide,
  cropImageEdge,
  Editor,
  fitImage,
  type ImageElement,
  panImageCrop,
  resizeImage,
} from "@ptica/extension-office/model";
import { PNG } from "pngjs";
import { tableDeck } from "../../packages/ooxml/examples/table-deck.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const deck = tableDeck();
deck.theme.fonts = referenceFonts;
const png = new PNG({ width: 160, height: 80 });
for (let y = 0; y < png.height; y++)
  for (let x = 0; x < png.width; x++) {
    const i = (y * png.width + x) * 4;
    png.data[i] = x < 80 ? 240 : 30;
    png.data[i + 1] = y < 40 ? 180 : 50;
    png.data[i + 2] = x % 20 < 3 || y % 20 < 3 ? 255 : 80;
    png.data[i + 3] = 255;
  }
export const images = { grid: new Uint8Array(PNG.sync.write(png)) };
const asset = { id: "grid", kind: "image", uri: "asset:grid", mimeType: "image/png", pixelWidth: 160, pixelHeight: 80 } as const;
deck.assets.push(asset);
const pictures = Array.from({ length: 6 }, (_, i) =>
  createImage(`image${i}`, "grid", createFrame(600000 + (i % 3) * 3900000, 500000 + Math.floor(i / 3) * 3100000, 3000000, 2400000)),
);
deck.slides.push(createSlide("images", pictures));
const editor = new Editor(deck);
editor.transact({ operations: fitImage(editor.deck, "image0", "contain") });
editor.transact({ operations: fitImage(editor.deck, "image1", "cover") });
editor.transact({ operations: [{ type: "setElementProps", elementId: "image1", props: { alpha: 40000 } }] });
editor.transact({
  operations: [
    {
      type: "setElementProps",
      elementId: "image2",
      props: { ...imagePlacement(pictures[2]!.frame, asset, "cover"), frame: { ...pictures[2]!.frame, rot: 900000, flipH: true } },
    },
  ],
});
const image = (i: number) => editor.deck.slides.at(-1)!.elements[i] as ImageElement;
editor.transact({ operations: cropImageEdge(image(3), "left", 700000) });
editor.transact({ operations: panImageCrop(image(3), 300000, 0) });
editor.transact({ operations: resizeImage(image(4), "se", -500000, -400000) });
editor.transact({ operations: cropImageEdge(image(5), "bottom", -500000) });
deck.slides = structuredClone(editor.deck.slides);

// @vitest-environment happy-dom
import { createEmptyDeck, type Fill } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { PropertyFields } from "./property-fields.ts";
import { fillFields } from "./shape-properties.ts";

it("画像の不透明度とタイルをパネルで変更し、未変更の切り取りを保持する", () => {
  const fill: Extract<Fill, { kind: "image" }> = { kind: "image", assetId: "image", crop: { left: 1000, top: 0, right: 0, bottom: 0 } };
  const fields = new PropertyFields(document.createElement("div"));
  const edit = fillFields(fields, fill, createEmptyDeck(), "塗り", "full", {
    apply: () => {},
    initial: fill,
    heading: "塗り",
    chooseImage: () => {},
  });
  const value = () => edit()(fill, "shape");
  expect(value()).toEqual(fill);
  const change = (key: string, value: string | boolean) => {
    const node = fields.fields.get(key)!;
    if (typeof value === "boolean") (node as HTMLInputElement).checked = value;
    else node.value = value;
    node.dispatchEvent(new Event("change", { bubbles: true }));
  };
  change("imageTile", true);
  change("imageAlpha", "47");
  change("imageTileScaleX", "50");
  change("imageTileX", "-1");
  change("imageTileFlip", "xy");
  expect(value()).toEqual({
    ...fill,
    alpha: 47000,
    tile: { x: -360000, y: 0, scaleX: 50000, scaleY: 100000, alignment: "tl", flip: "xy" },
  });
  change("imageTile", false);
  expect(value()).toEqual({ ...fill, alpha: 47000 });
});

import { expect, it } from "vitest";
import { createFrame, createShape } from "./factory.ts";
import { presetConnection, shapeTextRect } from "./preset-geometry.ts";

it("文字領域と接続点を標準定義から求める", () => {
  const diamond = createShape("d", "diamond", createFrame(0, 0, 200, 100));
  expect(shapeTextRect(diamond)).toEqual({ x: 50, y: 25, cx: 100, cy: 50 });
  expect(presetConnection(diamond, "top")).toMatchObject({ x: 100, y: 0 });
  const ellipse = createShape("e", "ellipse", createFrame(0, 0, 200, 100));
  expect(presetConnection(ellipse, "left")).toMatchObject({ x: 0, y: 50 });
});

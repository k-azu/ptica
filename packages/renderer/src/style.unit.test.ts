import { createEmptyDeck } from "@ptica/core";
import { expect, it } from "vitest";
import { gradientFillTile } from "./gradient-fill.ts";
import { pathGradientMarkup } from "./path-gradient.ts";
import { cssFill, cssFontFamily } from "./style.ts";

it("prefers the specified font and falls back to OS aliases", () => {
  expect(cssFontFamily("YuGothic")).toBe('"YuGothic", "游ゴシック", "Yu Gothic", "游ゴシック体", "Calibri", sans-serif');
  expect(cssFontFamily("Yu Gothic UI")).toBe('"Yu Gothic UI", "Calibri", sans-serif');
  expect(cssFontFamily('a"b\\c\nd')).toBe('"a\\"b\\\\c\\a d", "Calibri", sans-serif');
});

it("escapes CSS image fill URLs and guards 100% image crops against division by zero", () => {
  const theme = createEmptyDeck().theme;
  const escaped = cssFill(
    { kind: "image", assetId: "img", crop: { top: 0, right: 0, bottom: 0, left: 0 } },
    theme,
    200,
    100,
    1,
    () => 'https://example.com/a"b\\c\nd.png',
  );
  expect(escaped).toContain('url("https://example.com/a\\"b\\\\c\\a d.png")');

  const croppedOut = cssFill(
    { kind: "image", assetId: "img", crop: { top: 0, right: 50000, bottom: 0, left: 50000 } },
    theme,
    200,
    100,
    1,
    () => "https://example.com/ok.png",
  );
  expect(croppedOut).toBe("transparent");
});

it("escapes SVG attribute values in gradientFillTile", () => {
  const theme = createEmptyDeck().theme;
  const tile = gradientFillTile(
    {
      kind: "gradient",
      angle: 0,
      scaled: true,
      flip: "x",
      stops: [
        { position: 0, color: { kind: "rgb", value: "FF0000" } },
        { position: 100000, color: { kind: "rgb", value: "0000FF" } },
      ],
    },
    theme,
    100,
    50,
    'id"><script>',
  );
  expect(tile.svg).not.toContain('id="id"><script>');
  expect(tile.svg).toContain('id="id&quot;&gt;&lt;script&gt;-content"');

  const mesh = pathGradientMarkup(
    {
      kind: "gradient",
      angle: 0,
      scaled: true,
      path: { kind: "rect", focus: { left: 50000, top: 50000, right: 50000, bottom: 50000 } },
      stops: [
        { position: 0, color: { kind: "rgb", value: "FF0000" } },
        { position: 100000, color: { kind: "rgb", value: "0000FF" } },
      ],
    },
    theme,
    100,
    50,
    undefined,
    'mesh"><x>',
  );
  expect(mesh).toBeDefined();
  expect(mesh).not.toContain('id="mesh"><x>');
  expect(mesh).toContain('id="mesh&quot;&gt;&lt;x&gt;-stops"');
});

import {
  type CustomElementCreation,
  createFrame,
  defineCustomElement,
  ExtensionRegistry,
  insertionFrame,
  points,
} from "@ptica/core/app-api";
import Type from "typebox";
import { expect, it } from "vitest";

const wide = { cx: points(960), cy: points(540) };

it("fills the slide inset by a tenth when there is no aspect ratio", () => {
  expect(insertionFrame(wide)).toEqual(createFrame(points(96), points(54), points(768), points(432)));
});

it("fits a wider ratio to the width and centers it vertically", () => {
  expect(insertionFrame(wide, { aspectRatio: 4 })).toEqual(createFrame(points(96), points(174), points(768), points(192)));
});

it("fits a narrower ratio to the height and centers it horizontally", () => {
  expect(insertionFrame(wide, { aspectRatio: 1 })).toEqual(createFrame(points(264), points(54), points(432), points(432)));
});

it("uses the default width and centers the frame when it fits", () => {
  expect(insertionFrame(wide, { aspectRatio: 13 / 7, defaultWidth: points(260) })).toEqual(
    createFrame(points(350), points(200), points(260), points(140)),
  );
});

it("shrinks a default width wider than the inset area to its width, keeping the ratio", () => {
  expect(insertionFrame(wide, { aspectRatio: 2, defaultWidth: points(2000) })).toEqual(
    createFrame(points(96), points(78), points(768), points(384)),
  );
});

it("shrinks a default width whose height exceeds the inset area to its height, keeping the ratio", () => {
  expect(insertionFrame(wide, { aspectRatio: 0.5, defaultWidth: points(400) })).toEqual(
    createFrame(points(372), points(54), points(216), points(432)),
  );
});

it("returns integer EMU inside the slide", () => {
  for (const defaultWidth of [undefined, 1234567]) {
    const frame = insertionFrame({ cx: 12192001, cy: 6858001 }, { aspectRatio: 1.6, ...(defaultWidth ? { defaultWidth } : {}) });
    for (const value of [frame.x, frame.y, frame.cx, frame.cy]) expect(Number.isInteger(value)).toBe(true);
    expect(frame.cx / frame.cy).toBeCloseTo(1.6, 5);
    expect(frame.x + frame.cx).toBeLessThanOrEqual(12192001);
    expect(frame.y + frame.cy).toBeLessThanOrEqual(6858001);
  }
});

it("rejects a default width without an aspect ratio or that is not a positive integer EMU", () => {
  const Label = Type.Object({ text: Type.String() });
  const card = (size: object) =>
    new ExtensionRegistry({
      elements: [
        defineCustomElement({
          id: "test:card",
          version: 1,
          schema: Label,
          create: { description: "Card", schema: Label, build: (input) => ({ data: input }), ...size },
        }),
      ],
    });
  // @ts-expect-error A default width needs an aspect ratio.
  const widthOnly: CustomElementCreation = { description: "Card", schema: Label, defaultWidth: points(300), build: () => ({ data: {} }) };
  expect(() => card(widthOnly)).toThrow(/default width/);
  expect(() => card({ aspectRatio: 2, defaultWidth: 0 })).toThrow(/default width/);
  expect(() => card({ aspectRatio: 2, defaultWidth: 1.5 })).toThrow(/default width/);
  expect(() => card({ aspectRatio: 2, defaultWidth: points(300) })).not.toThrow();
});

import { expect, it } from "vitest";
import { stepZoom, zoomForKey } from "./zoom-control.ts";

it("steps through the zoom levels and stops at either end", () => {
  expect(stepZoom(1, 1)).toBe(1.5);
  expect(stepZoom(1, -1)).toBe(0.75);
  // A zoom between levels moves to the nearest level in that direction.
  expect(stepZoom(1.2, 1)).toBe(1.5);
  expect(stepZoom(1.2, -1)).toBe(1);
  expect(stepZoom(4, 1)).toBe(4);
  expect(stepZoom(0.25, -1)).toBe(0.25);
  expect(stepZoom(0.1, 1)).toBe(0.25);
});

it("reads the zoom that a key asks for, alone or with Ctrl, and leaves Alt and composition alone", () => {
  const key = (key: string, more: Partial<KeyboardEvent> = {}) =>
    zoomForKey({ key, ctrlKey: false, metaKey: false, altKey: false, shiftKey: false, ...more } as KeyboardEvent, 1);
  expect(["+", "=", "-", "0", "1", "2"].map((name) => key(name))).toEqual([1.5, 1.5, 0.75, "fit", 1, "selection"]);
  expect([key("+", { ctrlKey: true }), key("0", { metaKey: true })]).toEqual([1.5, "fit"]);
  expect([key("3"), key("1", { altKey: true }), key("1", { isComposing: true })]).toEqual(Array(3).fill(undefined));
});

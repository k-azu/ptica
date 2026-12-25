// @vitest-environment happy-dom
import type { ShapeElement } from "@ptica/core";
import { connectorPathPoints } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  ui = undefined;
  document.body.replaceChildren();
});

/** A connector that goes 2 cm to the right, 3 cm down and 2 cm to the right, with the focus on the slide. */
function open(geometry: "bentConnector2" | "bentConnector3") {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createShape("line", geometry, createFrame(1000000, 1000000, 4000000, 3000000))])];
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  const { canvas } = ui;
  canvas.select(["line"]);
  root.querySelector<HTMLElement>(".pg-canvas")!.focus();
  const line = () => canvas.editor.deck.slides[0]!.elements[0] as ShapeElement;
  return {
    canvas,
    press(key: string, init: KeyboardEventInit = {}) {
      document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
      return (document.activeElement as HTMLElement).dataset.handle;
    },
    corners: () => connectorPathPoints(line()).length,
    path: () => connectorPathPoints(line()),
  };
}

it("adds a detour to a side of a connector and moves it, with the keys", () => {
  const { canvas, press, corners, path } = open("bentConnector3");
  const before = path();
  expect(press("F2", { shiftKey: true })).toBe("adjust:0");
  expect(corners()).toBe(4);
  // The side in the middle has a handle that moves it, and Space puts a detour on it.
  expect(press(" ")).toBe("adjust:2");
  expect(corners()).toBe(8);
  const at = path()[3]!.x;
  press("ArrowRight");
  expect(path()[3]!.x).toBeGreaterThan(at);
  canvas.undo();
  canvas.undo();
  expect(path()).toEqual(before);
});

it("reaches the sides at the ends of a connector, where an arrow adds a detour across the line", () => {
  // This one has no handle that moves.
  const { press, corners, path } = open("bentConnector2");
  expect(press("F2", { shiftKey: true })).toBe("segment:0");
  expect(press("Tab")).toBe("segment:1");
  expect(press("Tab", { shiftKey: true })).toBe("segment:0");
  const [start] = path();
  // Along the line there is no detour, and the connector stays where it is.
  press("ArrowRight");
  expect([corners(), path()[0]]).toEqual([3, start]);
  expect(press("ArrowUp")).toBe("adjust:1");
  expect(corners()).toBe(7);
  expect(path()[0]).toEqual(start);
  expect(path()[2]!.y).toBeLessThan(start!.y);
});

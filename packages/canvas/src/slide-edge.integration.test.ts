// @vitest-environment happy-dom
import { createEmptyDeck, createSlide, Editor } from "@ptica/core/engine";
import { expect, it } from "vitest";
import { SlideCanvas } from "./slide-canvas.ts";

it("draws the edge of the slide 1px wide at every zoom, so that a white slide shows on white", () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [])];
  const root = document.body.appendChild(document.createElement("div"));
  const canvas = new SlideCanvas(root, { editor: new Editor(deck) });
  const { style } = root.querySelector<HTMLElement>(".pg-canvas")!;
  for (const [zoom, width] of [
    [0.25, "4px"],
    [1, "1px"],
    [2, "0.5px"],
  ] as const) {
    canvas.view.setZoom(zoom);
    expect([style.transform, style.boxShadow]).toEqual([`scale(${zoom})`, `0 0 0 ${width} var(--pg-border-control)`]);
  }
  canvas.dispose();
  root.remove();
});

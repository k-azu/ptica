// @vitest-environment happy-dom

import type { Insertion } from "@ptica/canvas";
import { PRESET_NAMES } from "@ptica/core/engine";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { afterEach, expect, it } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { SHAPE_CATALOG } from "./shape-catalog.ts";
import { shapeGallery } from "./shape-gallery.ts";
import { StandardEditor } from "./standard-editor.ts";
import { ViewChoices } from "./view-storage.ts";

afterEach(() => document.body.replaceChildren());

function gallery(geometries = SHAPE_CATALOG.map((shape) => shape.geometry), choices = new ViewChoices(undefined)) {
  const host = document.body.appendChild(document.createElement("div"));
  const inserted: Insertion[] = [];
  let placed = () => {};
  const search = shapeGallery(host, {
    geometries,
    choices,
    insert: (insertion, after) => {
      inserted.push(insertion);
      placed = after;
    },
  });
  return {
    inserted,
    search,
    /** The person put the shape on the slide. */
    place: () => placed(),
    shape: (id: string) => host.querySelector<HTMLButtonElement>(`[data-shape="${id}"]`),
    names: () => [...host.querySelectorAll("button")].map((button) => button.title),
    headings: () => [...host.querySelectorAll("h3")].map((heading) => heading.textContent),
    find(query: string) {
      search.value = query;
      search.dispatchEvent(new Event("input"));
    },
    press: (target: Element, key: string) => target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true })),
  };
}

it("names every preset once, and shows each with a picture and the lines by their three kinds", () => {
  expect(SHAPE_CATALOG.map((shape) => shape.geometry).sort()).toEqual([...PRESET_NAMES].sort());
  const { names, shape } = gallery();
  const lines = SHAPE_CATALOG.filter(({ category }) => category === "線・コネクタ");
  expect(names()).toHaveLength(PRESET_NAMES.length - lines.length + 3);
  expect(new Set(names()).size).toBe(names().length);
  expect(names().filter((name) => /^(直線|折れ線|曲線)/.test(name))).toEqual(["直線　L", "折れ線", "曲線"]);
  expect(shape("rightArrow")!.querySelector("svg path")).not.toBeNull();
});

it("offers the basic shapes without the ones of an extension", () => {
  const { inserted, shape } = gallery([]);
  expect(shape("star5")).toBeNull();
  shape("ellipse")!.click();
  shape("line:curved")!.click();
  expect(inserted).toEqual([
    { kind: "shape", geometry: "ellipse" },
    { kind: "line", connector: "curved" },
  ]);
});

it("finds a shape by its name, its category and its preset, and takes the first with Enter", () => {
  const { names, headings, find, inserted, press, search } = gallery();
  find("星5");
  expect(names()).toEqual(["星5"]);
  find("フローチャート");
  expect([headings(), names().length]).toEqual([["フローチャート"], 29]);
  find("ｒｉｇｈｔＡｒｒｏｗ");
  expect(names()).toContain("右矢印");
  find("星5");
  press(search, "Enter");
  expect(inserted).toEqual([{ kind: "shape", geometry: "star5" }]);
  find("見つからない名前");
  expect(names()).toEqual([]);
  expect(document.body.textContent).toContain("一致する図形がありません");
});

it("puts the shapes that the person put on the slide first, the last one in front, and not one that they gave up", () => {
  const choices = new ViewChoices(undefined);
  for (const [id, used] of [
    ["star5", true],
    ["cloud", false],
    ["line:elbow", true],
    ["star5", true],
  ] as const) {
    const { shape, place } = gallery(undefined, choices);
    shape(id)!.click();
    if (used) place();
  }
  const { headings, names, find } = gallery(undefined, choices);
  expect(headings()[0]).toBe("最近使った図形");
  expect(names().slice(0, 2)).toEqual(["星5", "折れ線"]);
  // A search shows each shape once.
  find("星5");
  expect(names()).toEqual(["星5"]);
  // A document without the shape does not offer it.
  expect(gallery([], choices).names()[0]).toBe("折れ線");
});

it("goes from the field into the shapes and back with the arrows, with one stop for Tab", () => {
  const { search, shape, press } = gallery();
  search.focus();
  press(search, "ArrowDown");
  const [first, second] = document.querySelectorAll<HTMLButtonElement>(".pg-shape-gallery button");
  expect(document.activeElement).toBe(first);
  press(first!, "ArrowRight");
  expect(document.activeElement).toBe(second);
  expect([first!.tabIndex, second!.tabIndex, shape("cloud")!.tabIndex]).toEqual([-1, 0, -1]);
  press(second!, "ArrowUp");
  expect(document.activeElement).toBe(search);
});

it("shows only the basic shapes and their format panel without the Office UI, even for an Office document", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const root = document.body.appendChild(document.createElement("div"));
  // The model includes the Office extension, but the screen shows only the UI that the SDK registers.
  const ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeRenderExtension) });
  try {
    expect([...root.querySelectorAll<HTMLButtonElement>(".pg-toolbar > button:not([hidden])")].map((button) => button.textContent)).toEqual(
      ["テキスト", "図形", "画像", "表"],
    );
    root.querySelector<HTMLButtonElement>('.pg-toolbar [aria-label="図形を挿入"]')!.click();
    expect(root.querySelector('[data-shape="star5"]')).toBeNull();
    root.querySelector<HTMLButtonElement>('[data-shape="ellipse"]')!.click();
    root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect(ui.canvas.editor.deck.slides[0]!.elements).toMatchObject([{ type: "shape", geometry: "ellipse" }]);
    await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
    // The format panel of basic elements works with its built-in fields alone.
    expect(root.querySelector('.pg-inspector [aria-label="塗りの色"]')).not.toBeNull();
    expect(root.textContent).not.toContain("点を編集");
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
  } finally {
    ui.dispose();
  }
});

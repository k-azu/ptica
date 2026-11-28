// @vitest-environment happy-dom
import { PRESET_NAMES } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { SHAPE_CATALOG, shapeGallery } from "./shape-gallery.ts";

it("標準図形187種類が重複なく日本語名とプレビューで表示される", () => {
  expect(SHAPE_CATALOG.map((s) => s.geometry).sort()).toEqual([...PRESET_NAMES].sort());
  const panel = document.createElement("div");
  shapeGallery(
    panel,
    () => {},
    SHAPE_CATALOG.map((s) => s.geometry),
  );
  expect(panel.querySelectorAll("button svg")).toHaveLength(188);
  expect(panel.querySelector("select")).toBeNull();
  const search = panel.querySelector("input")!;
  search.value = "star";
  search.dispatchEvent(new Event("input"));
  expect([...panel.querySelectorAll("button:not([hidden])")].map((b) => b.getAttribute("aria-label"))).toHaveLength(11);
});

it("基本編集のギャラリーには指定した基本図形だけを表示する", () => {
  const panel = document.createElement("div"),
    selected: string[] = [];
  shapeGallery(panel, (g) => selected.push(g));
  expect(panel.querySelector('[data-geometry="star5"]')).toBeNull();
  panel.querySelector<HTMLButtonElement>('[data-geometry="ellipse"]')!.click();
  expect(selected).toEqual(["ellipse"]);
});

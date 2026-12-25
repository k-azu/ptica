// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createSlide } from "@ptica/core";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, it } from "vitest";
import { createKpi } from "./index.ts";
import { kpiRenderExtension } from "./renderer.ts";

it("spaces the lines of a card by the size of its text, whatever the line height of the page around the slide", () => {
  const card = createKpi("kpi", createFrame(0, 0, 2600000, 1400000), { title: "売上", value: 120, unit: "万円", color: "E8F0FF" });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [card]));
  const page = document.body.appendChild(document.createElement("div"));
  page.style.lineHeight = "20px";
  const view = createRenderSdk(kpiRenderExtension).renderSlide(deck, "s", { document });
  page.append(view.element);
  const lines = [...view.element.querySelectorAll<HTMLElement>('[data-extension="example:kpi"] div div')];
  expect(lines.map((line) => line.textContent)).toEqual(["売上", "120 万円"]);
  expect(lines.map((line) => Number.parseFloat(getComputedStyle(line).lineHeight)).every((height) => height < 3)).toBe(true);
  view.dispose();
  page.remove();
});

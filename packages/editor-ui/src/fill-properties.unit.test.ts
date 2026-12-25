// @vitest-environment happy-dom
import { createEmptyDeck, type Fill } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { setField } from "../../../tests/fixtures/panel.ts";
import { fillSource } from "./fill-properties.ts";

/** What the color popover shows of a fill, drawn again after each change. */
function editor(fill: Fill, gradients: "full" | "basic" = "full") {
  const host = document.createElement("div");
  document.body.replaceChildren(host);
  const state = { fill };
  const source = () =>
    fillSource({
      fill: state.fill,
      deck: createEmptyDeck(),
      gradients,
      kinds: ["none", "solid", "gradient", "pattern", "image"],
      initial: { kind: "solid", color: { kind: "theme", value: "accent1" } },
      css: "",
      apply: (edit) => {
        state.fill = edit(state.fill, "shape");
        draw();
      },
      chooseImage: () => {},
    });
  const draw = () => {
    host.replaceChildren();
    source().render!(host);
  };
  draw();
  const field = <T extends HTMLElement>(label: string) => host.querySelector<T>(`[aria-label="${label}"]`)!;
  return {
    state,
    field,
    host,
    choose: (kind: Fill["kind"]) => source().choose(kind),
    change: (label: string, value: string | boolean) => setField(field(label), value),
  };
}
const gradient: Extract<Fill, { kind: "gradient" }> = {
  kind: "gradient",
  angle: 0,
  scaled: false,
  stops: [
    { position: 0, color: { kind: "rgb", value: "FFFFFF" } },
    { position: 100000, color: { kind: "rgb", value: "000000" } },
  ],
};

it("keeps what a document says of a gradient and no field shows", async () => {
  const loaded: Fill = {
    ...gradient,
    rotWithShape: false,
    flip: "xy",
    tileRect: { left: -10000, top: 20000, right: -100000, bottom: -100000 },
    path: { kind: "circle", focus: { left: 100000, top: 100000, right: 0, bottom: 0 } },
  };
  const { state, change } = editor(loaded);
  await change("分岐点の位置(%)", "10");
  expect(state.fill).toEqual({ ...loaded, stops: [{ ...gradient.stops[0], position: 10000 }, gradient.stops[1]] });
});

it("offers only the shapes of a gradient that basic documents have", () => {
  const { field } = editor(gradient, "basic");
  expect([...field<HTMLSelectElement>("グラデーションの形").options].map((option) => option.value)).toEqual(["linear", "circle"]);
});

it("changes the opacity and the tiles of a picture, and keeps its crop", async () => {
  const fill: Fill = { kind: "image", assetId: "image", crop: { left: 1000, top: 0, right: 0, bottom: 0 } };
  const { state, field, host, change } = editor(fill);
  expect(field("大きさ(%)")).toBeNull();
  const ways = () => [...host.querySelectorAll<HTMLElement>('[role="radiogroup"][aria-label="置き方"] [role="radio"]')];
  expect(ways().map((way) => [way.textContent, way.getAttribute("aria-checked")])).toEqual([
    ["いっぱいに", "true"],
    ["並べる", "false"],
  ]);
  await change("不透明度(%)", "47");
  ways()[1]!.click();
  await change("大きさ(%)", "50");
  await change("横にずらす(cm)", "-1");
  await change("1枚おきに左右反転", true);
  await change("1枚おきに上下反転", true);
  const start = [...host.querySelectorAll<HTMLElement>('[aria-label="並べ始める場所"] [role="radio"]')];
  expect(start).toHaveLength(9);
  start[8]!.click();
  expect(state.fill).toEqual({
    ...fill,
    alpha: 47000,
    tile: { x: -360000, y: 0, scaleX: 50000, scaleY: 50000, alignment: "br", flip: "xy" },
  });
  ways()[0]!.click();
  expect(state.fill).toEqual({ ...fill, alpha: 47000 });
});

it("goes from any kind of fill to another with the color it has, and from none to a color", () => {
  const { state, choose } = editor({ kind: "solid", color: { kind: "rgb", value: "123456" } });
  choose("gradient");
  expect(state.fill).toMatchObject({ kind: "gradient", stops: [{ color: { value: "123456" } }, {}] });
  choose("pattern");
  expect(state.fill).toMatchObject({ kind: "pattern", foreground: { value: "123456" } });
  choose("none");
  expect(state.fill).toEqual({ kind: "none" });
  choose("solid");
  expect(state.fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent1" } });
});

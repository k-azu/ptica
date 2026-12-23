// @vitest-environment happy-dom
import { createEmptyDeck, type Fill } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { PropertyFields } from "./property-fields.ts";
import { fillFields } from "./shape-properties.ts";

it("基準矩形の1辺と反転だけを変え、焦点と固定方向を保持する", () => {
  const fill: Extract<Fill, { kind: "gradient" }> = {
    kind: "gradient",
    angle: 0,
    scaled: false,
    rotWithShape: false,
    tileRect: { left: -10000, top: 20000, right: -100000, bottom: -100000 },
    path: { kind: "circle", focus: { left: 100000, top: 100000, right: 0, bottom: 0 } },
    stops: [
      { position: 0, color: { kind: "rgb", value: "FFFFFF" } },
      { position: 100000, color: { kind: "rgb", value: "000000" } },
    ],
  };
  const fields = new PropertyFields(document.createElement("div"));
  const edit = fillFields(fields, fill, createEmptyDeck(), "Fill", "full", { apply: () => {}, initial: fill, heading: "Fill" });
  const value = () => edit()(fill, "shape");
  expect(value()).toEqual(fill);
  for (const [key, next] of [
    ["gradientTile-right", "-50"],
    ["gradientFlip", "xy"],
  ]) {
    const input = fields.fields.get(key!)!;
    input.value = next!;
    input.dispatchEvent(new Event("change", { bubbles: true }));
  }
  expect(value()).toEqual({ ...fill, tileRect: { ...fill.tileRect, right: -50000 }, flip: "xy" });
});

it("基本編集は線形と円形の分岐点を編集でき、範囲外の塗りを選択肢に出さない", () => {
  const fields = new PropertyFields(document.createElement("div"));
  const fill: Extract<Fill, { kind: "gradient" }> = {
    kind: "gradient",
    angle: 0,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "rgb", value: "000000" } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
    ],
  };
  const edit = fillFields(fields, fill, createEmptyDeck(), "塗り", "basic", {
    apply: () => {},
    initial: fill,
    heading: "塗り",
  });
  expect(Array.from((fields.fields.get("gradientPath") as HTMLSelectElement).options, (o) => o.value)).toEqual(["linear", "circle"]);
  expect(fields.fields.has("gradientFlip")).toBe(false);
  expect(edit()(fill, "shape")).toEqual(fill);
});

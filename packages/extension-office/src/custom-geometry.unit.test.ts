import { createEmptyDeck, createFrame, createShape, createSlide, shapeOutline, shapeTextRect } from "@ptica/core/engine";
import { expect, it } from "vitest";
import { shapeAdjustmentHandles, validateDeck } from "./model.ts";
import type { CustomGeometry } from "./schema.ts";

const geometry: CustomGeometry = {
  adjustments: [["bend", "val 50"]],
  guides: [
    ["px", "*/ bend w 100"],
    ["py", "*/ bend h 100"],
  ],
  handles: [{ kind: "xy", position: ["px", "py"], controls: [{ axis: "x", name: "bend", min: "0", max: "100" }] }],
  rect: ["l", "t", "r", "b"],
  connections: [["hc", "t", "3cd4"]],
  paths: [
    {
      w: "100",
      h: "100",
      commands: [["moveTo", "0", "100"], ["cubicBezTo", "bend", "0", "100", "0", "100", "100"], ["lnTo", "0", "100"], ["close"]],
    },
  ],
};
function setup() {
  const shape = createShape("curve", "rect", createFrame(0, 0, 2000000, 1000000), { customGeometry: geometry });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [shape]));
  return { shape, deck };
}
it("ガイド式・文字領域・接続点とベジェ曲線を拡縮後も評価する", () => {
  const { shape, deck } = setup();
  expect(validateDeck(deck)).toEqual([]);
  expect(shapeOutline(shape).paths[0]!.d).toBe("M 0 1000000 C 1000000 0 2000000 0 2000000 1000000 L 0 1000000 Z");
  expect(shapeOutline(shape, 200, 100).paths[0]!.d).toBe("M 0 100 C 100 0 200 0 200 100 L 0 100 Z");
  expect(shapeTextRect(shape)).toEqual({ x: 0, y: 0, cx: 2000000, cy: 1000000 });
  expect(shapeOutline(shape).connections).toEqual([{ x: 1000000, y: 0 }]);
  expect(shapeAdjustmentHandles(shape)[0]).toMatchObject({ x: 1000000, y: 500000 });
});

it("パス寸法のないEMU座標とリテラルのガイドを描画単位へ変換する", () => {
  const { shape } = setup();
  shape.customGeometry = {
    ...geometry,
    guides: [["fixed", "val 500000"]],
    handles: [],
    rect: ["fixed", "t", "r", "b"],
    connections: [["fixed", "t", "3cd4"]],
    paths: [
      {
        commands: [
          ["moveTo", "0", "0"],
          ["lnTo", "fixed", "h"],
          ["lnTo", "w", "0"],
        ],
      },
    ],
  };
  expect(shapeOutline(shape, 200, 100)).toMatchObject({
    paths: [{ d: "M 0 0 L 50 100 L 200 0" }, { d: "M 0 0 L 50 100 L 200 0" }],
    textRect: { x: 50, y: 0, cx: 150, cy: 100 },
    connections: [{ x: 50, y: 0 }],
  });
});

it("編集時にも評価する調整ハンドルとガイドの不正を検証で拒否する", () => {
  for (const change of [
    (g: CustomGeometry) => {
      g.handles[0]!.position[0] = "absent";
    },
    (g: CustomGeometry) => {
      g.handles[0]!.controls[0]!.min = "absent";
    },
    (g: CustomGeometry) => {
      g.guides[0]![1] = "val";
    },
    (g: CustomGeometry) => {
      g.paths[0]!.commands[0] = ["moveTo", "999999999999999999999999999999999999999", "0"];
    },
  ]) {
    const { deck, shape } = setup();
    shape.customGeometry = structuredClone(geometry);
    change(shape.customGeometry);
    expect(validateDeck(deck).some((d) => d.code === "invalid-custom-geometry")).toBe(true);
  }
});

it("reports a freeform text box and an xy handle with a polar control as invalid freeforms, with the reason", () => {
  const reason = (change: (shape: ReturnType<typeof setup>["shape"]) => void) => {
    const { deck, shape } = setup();
    shape.customGeometry = structuredClone(geometry);
    change(shape);
    return validateDeck(deck).filter((d) => d.code === "invalid-custom-geometry");
  };
  const invalid = (message: string) => [
    expect.objectContaining({ severity: "error", message, path: ["slides", 0, "elements", 0, "customGeometry"] }),
  ];
  expect(reason((shape) => void Object.assign(shape, { textBox: true }))).toEqual(
    invalid("Cannot evaluate the freeform: Invalid freeform type or path count."),
  );
  const polar = (shape: ReturnType<typeof setup>["shape"]) => {
    shape.customGeometry!.handles[0]!.controls[0]!.axis = "angle";
  };
  expect(reason(polar)).toEqual(invalid("Cannot evaluate the freeform: Invalid freeform adjustment axis."));
});

import type { JsonValue } from "@ptica/extension-office/model";
import { parse, View } from "vega";
import { expressionInterpreter } from "vega-interpreter";
import { compile, type TopLevelSpec } from "vega-lite";
import { expect, it } from "vitest";
import { sampleVegaLiteSpec, type VegaLiteData } from "./index.ts";
import { captureVegaLiteData } from "./state.ts";

async function render(data: VegaLiteData) {
  const spec = compile(structuredClone(data.spec) as unknown as TopLevelSpec).spec;
  return new View(parse(spec, undefined, { ast: true }), { renderer: "none", expr: expressionInterpreter }).runAsync();
}
const scatter = (parameter: JsonValue): VegaLiteData => ({
  spec: {
    data: {
      values: [
        { amount: 1, total: 2 },
        { amount: 3, total: 4 },
      ],
    },
    mark: "point",
    params: [parameter],
    encoding: { x: { field: "amount", type: "quantitative" }, y: { field: "total", type: "quantitative" } },
  },
});

it("スライダーの現在値を初期値に保存し、別Viewでもフィルタを復元する", async () => {
  const data = { spec: structuredClone(sampleVegaLiteSpec) };
  const view = await render(data);
  try {
    await view.signal("minimum", 30).runAsync();
    const saved = captureVegaLiteData(data, view);
    expect((saved.spec.params as { value: number }[])[0]!.value).toBe(30);
    expect((data.spec.params as { value: number }[])[0]!.value).toBe(0);
    const restored = await render(saved);
    try {
      expect(restored.signal("minimum")).toBe(30);
    } finally {
      restored.finalize();
    }
  } finally {
    view.finalize();
  }
});
it.each([undefined, "scales"])("範囲選択・ズーム・パンをデータ座標で保存し復元する（bind=%s）", async (bind) => {
  const data = scatter({ name: "brush", select: "interval", ...(bind ? { bind } : {}) });
  const view = await render(data);
  try {
    await view.signal("brush_amount", [1.25, 2.5]).signal("brush_total", [2.5, 3.5]).runAsync();
    const saved = captureVegaLiteData(data, view);
    expect((saved.spec.params as { value: unknown }[])[0]!.value).toEqual({ x: [1.25, 2.5], y: [2.5, 3.5] });
    const restored = await render(saved);
    try {
      expect(restored.signal("brush")).toEqual(view.signal("brush"));
      if (bind) {
        expect(restored.scale("x").domain()).toEqual([1.25, 2.5]);
        expect(restored.scale("y").domain()).toEqual([2.5, 3.5]);
      }
    } finally {
      restored.finalize();
    }
  } finally {
    view.finalize();
  }
});
it("明示したフィールドによる点選択を初期値に保存する", async () => {
  const data = scatter({ name: "pick", select: { type: "point", fields: ["amount"] } });
  const view = await render(data);
  try {
    await view.data("pick_store", [{ unit: "", fields: [{ field: "amount", type: "E" }], values: [3] }]).runAsync();
    const saved = captureVegaLiteData(data, view);
    expect((saved.spec.params as { value: unknown }[])[0]!.value).toEqual([{ amount: 3 }]);
    const restored = await render(saved);
    try {
      expect(restored.signal("pick")).toEqual(view.signal("pick"));
    } finally {
      restored.finalize();
    }
  } finally {
    view.finalize();
  }
});
it("未選択状態を保存すると以前の初期選択を解除する", async () => {
  const data = scatter({ name: "pick", select: { type: "point", fields: ["amount"] }, value: [{ amount: 3 }] });
  const view = await render(data);
  try {
    await view.data("pick_store", []).runAsync();
    const saved = captureVegaLiteData(data, view);
    expect((saved.spec.params as object[])[0]).not.toHaveProperty("value");
    const restored = await render(saved);
    try {
      expect(restored.signal("pick")).toEqual({});
    } finally {
      restored.finalize();
    }
  } finally {
    view.finalize();
  }
});
it("内部IDだけの点選択は保存できない理由を返し、元仕様を変更しない", async () => {
  const data = scatter({ name: "pick", select: "point" });
  const before = structuredClone(data);
  const view = await render(data);
  try {
    await view.data("pick_store", [{ unit: "", _vgsid_: 1 }]).runAsync();
    expect(() => captureVegaLiteData(data, view)).toThrow(
      expect.objectContaining({ code: "unsupported-view-state", message: expect.stringContaining("select.fields") }),
    );
    expect(data).toEqual(before);
  } finally {
    view.finalize();
  }
});

it("一軸だけの初期選択を解除しても投影軸を増やさない", async () => {
  const data = scatter({ name: "brush", select: "interval", value: { x: [1, 2] } });
  const view = await render(data);
  try {
    await view.data("brush_store", []).runAsync();
    const saved = captureVegaLiteData(data, view);
    expect((saved.spec.params as { select: unknown }[])[0]!.select).toEqual({ type: "interval", encodings: ["x"] });
    const restored = await render(saved);
    try {
      expect(restored.signal("brush")).toEqual({});
      expect(() => restored.signal("brush_total")).toThrow("Unrecognized signal name");
    } finally {
      restored.finalize();
    }
  } finally {
    view.finalize();
  }
});
it("concat内の独立した選択を子のパラメーターに保存する", async () => {
  const left = scatter({ name: "leftBrush", select: "interval" }).spec;
  const right = scatter({ name: "rightBrush", select: "interval" }).spec;
  const data: VegaLiteData = { spec: { hconcat: [left, right] } };
  const view = await render(data);
  try {
    await view
      .data("leftBrush_store", [
        {
          unit: "concat_0",
          fields: [
            { field: "amount", channel: "x", type: "R" },
            { field: "total", channel: "y", type: "R" },
          ],
          values: [
            [1.2, 2.5],
            [2.2, 3.5],
          ],
        },
      ])
      .runAsync();
    const saved = captureVegaLiteData(data, view);
    const restored = await render(saved);
    try {
      expect(restored.signal("leftBrush")).toEqual(view.signal("leftBrush"));
      expect(restored.signal("rightBrush")).toEqual({});
    } finally {
      restored.finalize();
    }
  } finally {
    view.finalize();
  }
});
it("共有選択のビュー別状態は不正確な初期値へ変換せず拒否する", async () => {
  const unit = scatter({ name: "unused", select: "interval" }).spec;
  delete unit.params;
  const data: VegaLiteData = { spec: { hconcat: [unit, structuredClone(unit)], params: [{ name: "brush", select: "interval" }] } };
  const before = structuredClone(data);
  const view = await render(data);
  try {
    await view
      .data("brush_store", [{ unit: "concat_0", fields: [{ field: "amount", channel: "x", type: "R" }], values: [[1, 2]] }])
      .runAsync();
    expect(() => captureVegaLiteData(data, view)).toThrow(
      expect.objectContaining({ code: "unsupported-view-state", message: expect.stringContaining("multiple views") }),
    );
    expect(data).toEqual(before);
  } finally {
    view.finalize();
  }
});
it("ホバー連動のpoint選択は現在の対象を固定しない", async () => {
  const data = scatter({ name: "hovered", select: { type: "point", fields: ["amount"], on: "pointerover" } });
  const view = await render(data);
  try {
    await view.data("hovered_store", [{ unit: "", fields: [{ field: "amount", type: "E" }], values: [3] }]).runAsync();
    expect(captureVegaLiteData(data, view)).toEqual(data);
  } finally {
    view.finalize();
  }
});

it("変数名にドル記号があっても現在値を保存する", async () => {
  const data = scatter({ name: "$minimum", value: 0 });
  const view = await render(data);
  try {
    await view.signal("$minimum", 12).runAsync();
    const saved = captureVegaLiteData(data, view);
    expect((saved.spec.params as { value: number }[])[0]!.value).toBe(12);
  } finally {
    view.finalize();
  }
});

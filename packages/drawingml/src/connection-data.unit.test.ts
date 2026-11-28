import { expect, it } from "vitest";
import { connectionDefinition, geometryGuideValues, PRESET_NAMES, presetDefinition, presetOutline } from "./geometry.ts";

it("編集用に抜き出した接続点は全プリセットで描画の接続点と同じ位置になる", () => {
  for (const name of PRESET_NAMES) {
    for (const overrides of [{}, Object.fromEntries(presetDefinition(name).adjustments.map(([id]) => [id!, 21000]))]) {
      const def = connectionDefinition(name);
      const value = geometryGuideValues(def, 1280000, 640000, overrides, name);
      expect(
        def.connections.map(([x, y]) => ({ x: value(x), y: value(y) })),
        name,
      ).toEqual(presetOutline(name, 1280000, 640000, overrides).connections);
    }
  }
});

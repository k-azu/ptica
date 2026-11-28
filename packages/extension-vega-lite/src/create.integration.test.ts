import { createFrame } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createVegaLiteExtensions, sampleVegaLiteSpec, VEGA_LITE_ID } from "./index.ts";

it("配置から作るVega-Liteグラフは、挿入と同じ内容で、仕様の検証も同じに行う", () => {
  const extensions = createVegaLiteExtensions();
  const frame = createFrame(0, 0, 4800000, 3000000);
  const element = extensions.createElement(VEGA_LITE_ID, "chart", { spec: sampleVegaLiteSpec }, frame);
  expect(element).toMatchObject({ id: "chart", extension: VEGA_LITE_ID, dataVersion: 1, frame, name: "Vega-Lite chart" });
  expect(element.data).toEqual({ spec: sampleVegaLiteSpec });
  expect(extensions.creationAspectRatio(VEGA_LITE_ID)).toBeCloseTo(1.6);
  expect(() =>
    extensions.createElement(VEGA_LITE_ID, "bad", { spec: { ...sampleVegaLiteSpec, data: { url: "https://example.com/a.json" } } }, frame),
  ).toThrow("External URLs");
});

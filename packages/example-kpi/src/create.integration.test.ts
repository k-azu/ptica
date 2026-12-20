import { createFrame } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createKpi, createKpiExtensions, KPI_ID } from "./index.ts";

it("配置から作るKPIカードは、挿入と同じ内容になり、不正な色を拒否する", () => {
  const extensions = createKpiExtensions();
  const frame = createFrame(0, 0, 2600000, 1400000);
  const data = { title: "売上", value: 120, unit: "億円", color: "1F6FEB" };
  expect(extensions.createElement(KPI_ID, "kpi", data, frame)).toEqual(createKpi("kpi", frame, data));
  expect(() => extensions.createElement(KPI_ID, "bad", { ...data, color: "red" }, frame)).toThrow(
    expect.objectContaining({ code: "extension-input" }),
  );
});

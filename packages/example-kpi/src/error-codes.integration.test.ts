// A host branches on the code of an error from the KPI card's command.
import { createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import { createKpi, kpiExtension } from "./index.ts";

it("names the code of an update whose card does not exist", () => {
  const data = { title: "Sales", value: 120, unit: "units", color: "1F6FEB" };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createKpi("kpi", createFrame(0, 0, 2600000, 1400000), data)]));
  const editor = new Editor(deck, { extensions: kpiExtension.model });
  expect(editor.command("example.kpi.update", { elementId: "kpi", data })).toHaveLength(1);
  expect(() => editor.command("example.kpi.update", { elementId: "missing", data })).toThrow(
    expect.objectContaining({ name: "OperationError", code: "not-found" }),
  );
});

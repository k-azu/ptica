// A host branches on the code of an error from the KPI card's command, or from opening a document with a card that it
// cannot migrate.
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

it("names the code of a card whose legacy data it cannot migrate", () => {
  const card = createKpi("kpi", createFrame(0, 0, 2600000, 1400000), { title: "Sales", value: 120, unit: "units", color: "1F6FEB" });
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [{ ...card, dataVersion: 0, data: { title: "Sales", value: 120 } }]));
  expect(() => new Editor(deck, { extensions: kpiExtension.model })).toThrow(
    expect.objectContaining({
      name: "OperationError",
      code: "extension-migration",
      message: "Cannot migrate the data of kpi (example:kpi): Invalid legacy KPI data.",
    }),
  );
});

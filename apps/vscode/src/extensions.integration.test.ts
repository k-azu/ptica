import { CHART_ID, chartFromTsv } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { createVennDiagram } from "@ptica/extension-smartart";
import { sampleVegaLiteSpec, VEGA_LITE_ID } from "@ptica/extension-vega-lite";
import { expect, it } from "vitest";
import { vscodeEditorUi } from "./editor-ui.ts";
import { documentExtensions, documentSdk } from "./extensions.ts";

it("asks the view to draw only the custom elements that PowerPoint cannot show natively", async () => {
  const extensions = documentExtensions();
  const frame = createFrame(0, 0, 3000000, 2000000);
  const chart = extensions.createElement(CHART_ID, "chart", chartFromTsv("項目\t件数\n前期\t2", "bar", "集計"), frame);
  const vega = extensions.createElement(VEGA_LITE_ID, "vega", { spec: sampleVegaLiteSpec }, frame);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [chart, vega]));
  const asked: string[][] = [];
  const sdk = documentSdk();
  const drawn = sdk.exportPptx(
    sdk.storeDocument(deck),
    {},
    {
      drawStaticImages: async (_deck, _images, ids) => {
        asked.push([...ids]);
        throw new Error("drawn");
      },
    },
  );
  await expect(drawn).rejects.toThrow("drawn");
  expect(asked).toEqual([["vega"]]);
});

it("gives the view and the extension host the same extensions", () => {
  expect(vscodeEditorUi().sdk.extensions.capabilities()).toEqual(documentSdk().extensions.capabilities());
});

it("marks the text of SmartArt in the view as the Office render bundle does", () => {
  const venn = createVennDiagram("venn", createFrame(0, 0, 2000000, 2000000), ["A", "B"]);
  const ids = vscodeEditorUi().sdk.renderOptions().diagramTextIds?.(venn);
  expect(ids?.size).toBe(2);
  expect(ids).toEqual(officeRenderExtension.diagramTextIds(venn));
});

it("offers the exports of the extensions to other formats", () => {
  expect(documentSdk().exporters).toEqual([
    { id: "example.kpi.json", label: "KPI一覧(JSON)", mimeType: "application/json", extension: "json" },
  ]);
});

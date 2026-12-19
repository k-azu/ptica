import { createHash } from "node:crypto";
import { unzipSync } from "fflate";
import { chartDeck } from "../../packages/ooxml/examples/chart-deck.ts";
import { updateChartWorkbook } from "../../packages/ooxml/src/chart-api.ts";
import { exportPptx, officeSdk } from "./office-sdk.ts";

const deck = chartDeck();
const digest = (bytes: Uint8Array) => createHash("sha256").update(bytes).digest("hex");
const document = officeSdk.saveDocument(deck, {});
const presentation = (await exportPptx(deck)).data;
const workbook = unzipSync(presentation)["ppt/embeddings/chart1.xlsx"]!;
const editedWorkbook = updateChartWorkbook(workbook, "Sheet1", new Map([["B2", 42]]));

console.log(
  JSON.stringify({
    document: digest(document),
    presentation: digest(presentation),
    workbook: digest(workbook),
    editedWorkbook: digest(editedWorkbook),
  }),
);

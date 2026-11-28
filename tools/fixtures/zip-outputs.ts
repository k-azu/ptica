import { createHash } from "node:crypto";
import { saveDocument } from "@ptica/extension-office/document";
import { exportPptx } from "@ptica/extension-office/pptx";
import { unzipSync } from "fflate";
import { chartDeck } from "../../packages/ooxml/examples/chart-deck.ts";
import { updateChartWorkbook } from "../../packages/ooxml/src/chart-api.ts";

const deck = chartDeck();
const digest = (bytes: Uint8Array) => createHash("sha256").update(bytes).digest("hex");
const document = saveDocument(deck, {});
const presentation = exportPptx(deck).data;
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

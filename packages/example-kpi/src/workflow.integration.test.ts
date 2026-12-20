import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { officeExtension } from "@ptica/extension-office";
import { Editor } from "@ptica/extension-office/app-api";
import { type CustomElement, createDeck, createFrame, createSlide, moveBy } from "@ptica/extension-office/model";
import { createDeckTools } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { createKpi, createKpiExtensions, kpiExtension } from "./index.ts";

// Runs the .NET Open XML SDK validator in a child process.
// It takes over four seconds in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 30_000;

const sdk = createSlideSdk(officeExtension, kpiExtension);
const data = { title: "売上", value: 120, unit: "万円", color: "E8F0FF" };
function sample() {
  const deck = createDeck();
  deck.slides.push(createSlide("s", [createKpi("kpi", createFrame(0, 0, 3000000, 2000000), data)]));
  return deck;
}
it("KPIを保存・未登録で移動・再保存しても独自データを保持する", () => {
  const initial = sample(),
    unknown = new Editor(loadDocument(officeSdk.saveDocument(initial, {})).deck);
  expect(unknown.transact({ operations: moveBy(unknown.deck, ["kpi"], 100, 200) }).ok).toBe(true);
  const loaded = loadDocument(officeSdk.saveDocument(unknown.deck, {}));
  const restored = new Editor(loaded.deck, { extensions: createKpiExtensions() });
  expect((restored.deck.slides[0]!.elements[0] as CustomElement).data).toEqual(data);
});
it("同じCommandがLLM提案・承認・Undoを通り、不正値と同時更新を拒否する", () => {
  const editor = new Editor(sample(), { extensions: createKpiExtensions() }),
    tools = createDeckTools(editor);
  expect(tools.definitions.some((t) => t.name === "propose_extension")).toBe(true);
  expect(JSON.parse(tools.execute("get_extensions", {}).content).commands.map((c: { name: string }) => c.name)).toEqual([
    "example.kpi.update",
  ]);
  const input = {
    baseVersion: 0,
    command: "example.kpi.update",
    arguments: { elementId: "kpi", data: { ...data, value: 240 } },
    label: "売上更新",
  };
  const response = tools.execute("propose_extension", input);
  expect(response.isError, response.content).toBe(false);
  expect((editor.deck.slides[0]!.elements[0] as CustomElement).data).toEqual(data);
  const id = JSON.parse(response.content).proposalId;
  expect(tools.accept(id).ok).toBe(true);
  editor.undo();
  expect((editor.deck.slides[0]!.elements[0] as CustomElement).data).toEqual(data);
  expect(
    tools.execute("propose_extension", {
      ...input,
      baseVersion: editor.version,
      arguments: { elementId: "kpi", data: { ...data, value: "不正" } },
    }).isError,
  ).toBe(true);
});
it("exports the custom data as native text and shapes deterministically, and as an unsupported box without the extension", async () => {
  const deck = sample();
  const exported = await sdk.exportPptx(sdk.storeDocument(deck));
  expect((await sdk.exportPptx(sdk.storeDocument(deck))).data).toEqual(exported.data);
  const xml = strFromU8(unzipSync(exported.data)["ppt/slides/slide1.xml"]!);
  expect(xml).toContain("<p:grpSp>");
  expect(xml).toContain("120 万円");
  expect(xml).toContain("売上");
  expect(exported.diagnostics.some((d) => d.code === "custom-data-not-exported")).toBe(true);
  expect((await exportPptx(deck)).diagnostics).toContainEqual(
    expect.objectContaining({ code: "custom-element-unsupported", path: ["slides", 0, "elements", 0] }),
  );
});
it("Exporterの選択・入力の不変性・重複登録を保証する", async () => {
  const deck = sdk.storeDocument(sample());
  const before = JSON.stringify(deck);
  expect(sdk.exporters.map((exporter) => exporter.id)).toEqual(["example.kpi.json"]);
  expect(strFromU8((await sdk.exportAs("example.kpi.json", deck)).data)).toContain("売上");
  expect(JSON.stringify(deck)).toBe(before);
  const exporter = kpiExtension.exporters[0]!;
  expect(() => createSlideSdk(kpiExtension, { id: "copy", exporters: [exporter] })).toThrow(/duplicate/);
  const bad = createSlideSdk({
    ...kpiExtension,
    exporters: [
      {
        ...exporter,
        export: (d) => {
          d.slides.length = 0;
          return { data: new Uint8Array(), diagnostics: [] };
        },
      },
    ],
  });
  // Writing to the frozen input throws inside the exporter, which reaches the host as an export error with a code.
  await expect(bad.exportAs("example.kpi.json", deck)).rejects.toMatchObject({ name: "OperationError", code: "extension-export" });
  expect(JSON.stringify(deck)).toBe(before);
});
it("KPIのPPTXがOpen XML SDKの検証を通る", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const dir = mkdtempSync(join(tmpdir(), "ptica-kpi-")),
    file = join(dir, "kpi.pptx");
  try {
    writeFileSync(file, (await sdk.exportPptx(sdk.storeDocument(sample()))).data);
    execFileSync(
      "dotnet",
      ["run", "--no-build", "--project", new URL("../../../tools/ooxml-validate", import.meta.url).pathname, "--", file],
      {
        stdio: "pipe",
      },
    );
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

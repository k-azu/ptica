import { Editor, locateElement } from "@ptica/extension-office/app-api";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { type CustomElement, createDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { createDeckTools } from "@ptica/llm-tools";
import { describe, expect, it } from "vitest";
import { createVegaLite, createVegaLiteExtensions, sampleVegaLiteSpec, validateVegaLite } from "./index.ts";

function editor() {
  const deck = createDeck();
  deck.slides.push(createSlide("slide"));
  return new Editor(deck, { extensions: createVegaLiteExtensions() });
}
it("仕様を検証し、文書外データと再現できない式を拒否する", () => {
  expect(validateVegaLite({ spec: sampleVegaLiteSpec })).toEqual([]);
  expect(
    validateVegaLite({ spec: { ...sampleVegaLiteSpec, params: [{ name: "nearest", select: { type: "point", nearest: true } }] } }),
  ).toEqual([]);
  expect(validateVegaLite({ spec: { mark: "invalid" } }).length).toBeGreaterThan(0);
  expect(validateVegaLite({ spec: { ...sampleVegaLiteSpec, data: { url: "https://example.com/data.csv" } } }).join()).toContain(
    "External URLs",
  );
  expect(validateVegaLite({ spec: { ...sampleVegaLiteSpec, transform: [{ calculate: "random()", as: "x" }] } }).join()).toContain(
    "random values",
  );
  expect(validateVegaLite({ spec: { ...sampleVegaLiteSpec, data: { values: [{ url: "ただの列名" }] } } })).toEqual([]);
});
it("人間とLLMが同じCommandで作成・更新し、Undoと文書保存で仕様を保持する", () => {
  const ed = editor();
  const tools = createDeckTools(ed);
  const initial = ed.deck;
  const result = tools.execute("propose_extension", {
    baseVersion: ed.version,
    command: "vegaLite.insert",
    arguments: { slideId: "slide", id: "chart", spec: sampleVegaLiteSpec },
    label: "グラフを追加",
  });
  expect(result).not.toHaveProperty("error");
  expect(ed.deck).toBe(initial);
  const proposal = tools.pending()[0]!.proposal;
  expect(ed.accept(proposal).ok).toBe(true);
  const inserted = ed.deck;
  expect(ed.transact({ operations: ed.command("vegaLite.setParameter", { elementId: "chart", name: "minimum", value: 30 }) }).ok).toBe(
    true,
  );
  expect(
    ((locateElement(ed.deck, "chart")!.element as CustomElement).data as { spec: { params: { value: number }[] } }).spec.params[0]!.value,
  ).toBe(30);
  expect(ed.undo()?.ok).toBe(true);
  expect(ed.deck).toEqual(inserted);
  expect(ed.undo()?.ok).toBe(true);
  expect(ed.deck).toEqual(initial);
  ed.redo();
  ed.redo();
  const loaded = loadDocument(saveDocument(ed.deck, {}));
  expect(loaded.deck).toEqual(ed.deck);
  const missing = new Editor(loaded.deck);
  expect(missing.deck).toEqual(ed.deck);
  expect(missing.transact({ operations: [{ type: "setCustomData", elementId: "chart", dataVersion: 1, data: {} }] }).ok).toBe(false);
});
it("直接の低水準操作でも不正な仕様を確定できない", () => {
  const ed = editor();
  const element = createVegaLite("chart", createFrame(0, 0, 1000000, 1000000), sampleVegaLiteSpec);
  expect(ed.transact({ operations: [{ type: "insertElement", slideId: "slide", parentId: null, index: 0, element }] }).ok).toBe(true);
  const before = ed.deck;
  expect(
    ed.transact({ operations: [{ type: "setCustomData", elementId: "chart", dataVersion: 1, data: { spec: { mark: "bad" } } }] }).ok,
  ).toBe(false);
  expect(ed.deck).toBe(before);
});

it("nearestを含む複数グラフの提案を適用しUndoでまとめて戻せる", () => {
  const ed = editor();
  const spec = {
    ...sampleVegaLiteSpec,
    params: [{ name: "hover", select: { type: "point", nearest: true, on: "pointerover", fields: ["category"] } }],
  };
  const before = ed.deck;
  const proposal = ed.propose({
    baseVersion: ed.version,
    operations: [1, 2].flatMap((i) => ed.command("vegaLite.insert", { slideId: "slide", id: `retry10-chart-${i}`, spec })),
  });
  expect(proposal.errors).toEqual([]);
  expect(ed.accept(proposal).ok).toBe(true);
  expect(ed.deck.slides[0]!.elements).toHaveLength(2);
  expect(ed.undo()?.ok).toBe(true);
  expect(ed.deck).toEqual(before);
});

describe("テーマの既定", () => {
  it("系列の色とフォントの既定をテーマから作り、仕様のconfigを優先する", async () => {
    const { themeConfig } = await import("./renderer.ts");
    const theme = {
      name: "t",
      colors: {
        dk1: "111111",
        lt1: "FFFFFF",
        dk2: "222222",
        lt2: "EEEEEE",
        accent1: "1F3864",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      fonts: { major: { latin: "Head", eastAsian: "見出し" }, minor: { latin: "Body", eastAsian: "本文" } },
    };
    const config = themeConfig(theme) as { range: { category: string[] }; font: string; title: { font: string } };
    expect(config.range.category.slice(0, 2)).toEqual(["#1F3864", "#ED7D31"]);
    expect(config.font).toBe("Body");
    expect(config.title.font).toBe("Head");
    expect(themeConfig(undefined)).toEqual({});
  });
});

it("作成・更新のCommandの説明で、複合図の子グラフの寸法を枠に合わせなくてよいことを伝える", () => {
  const commands = new Map(
    createVegaLiteExtensions()
      .commands()
      .map((command) => [command.name, command.description]),
  );
  for (const name of ["vegaLite.insert", "vegaLite.update"]) {
    expect(commands.get(name)).toContain("fit the element frame");
    expect(commands.get(name)).toContain("relative sizes");
  }
});

// read_deckの読み取りの大きさに関わる振る舞い。読み取りは会話に残って毎ターン送り直すので、
// 同じ情報を重ねて返さず、既定値を省き、編集する要素だけを1回で読めるようにする。

import { Editor, ExtensionRegistry } from "@ptica/extension-office/app-api";
import { type CustomElement, createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import Type from "typebox";
import { expect, it, vi } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { toolDefinitions } from "./definitions.ts";
import { createDeckTools } from "./index.ts";
import { OMITTED_DEFAULTS } from "./read-points.ts";

const registry = () =>
  new ExtensionRegistry({
    elements: [
      {
        id: "test:chart",
        version: 1,
        schema: Type.Object({ values: Type.Array(Type.Number()) }, { additionalProperties: false }),
        create: {
          description: "棒グラフ。inputは{ values }",
          schema: Type.Object({ values: Type.Array(Type.Number()) }, { additionalProperties: false }),
          aspectRatio: 2,
          build: (input) => ({ data: input, name: "グラフ" }),
        },
      },
    ],
  });

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("a"), createSlide("b"));
  const editor = new Editor(deck, { extensions: registry() });
  const tools = createDeckTools(editor, { measureText: () => ({ width: 100000, height: 254000 }) });
  const table = (slideId: string, id: string) => ({
    type: "addTable",
    slideId,
    id,
    rect: { x: 20, y: 20, width: 300, height: 120 },
    preset: "header",
    fontSize: 14,
    values: [
      ["地域", "件数"],
      ["東", 1],
      ["西", 2],
    ],
  });
  const created = toolValue(
    tools.execute("propose_edits", {
      baseVersion: 0,
      label: "準備",
      edits: [
        table("a", "t1"),
        table("b", "t2"),
        { type: "addContent", slideId: "b", content: { type: "text", id: "note", x: 20, y: 200, width: 300, height: 40, text: "注記" } },
        // 全体・スライドの要約では省略される大きさの値。
        {
          type: "addContent",
          slideId: "b",
          content: {
            type: "custom",
            extension: "test:chart",
            id: "chart",
            x: 340,
            y: 20,
            width: 200,
            input: { values: Array.from({ length: 1500 }, (_, i) => i) },
          },
        },
      ],
    }),
  );
  expect(tools.accept(created.proposalId).ok).toBe(true);
  const read = (args: Record<string, unknown>) => {
    const result = tools.execute("read_deck", args);
    return { ...result, value: result.isError ? toolError(result) : toolValue(result) };
  };
  return { editor, tools, read };
}

it("複数の要素をスライドをまたいで1回で読み、表のセルと独自要素の値を省略せずに返す", () => {
  const { read } = setup();
  const { value } = read({ elementIds: ["t1", "t2", "chart"] });
  expect(value.pt.slides.map((s: { id: string; elements: { elementId: string }[] }) => [s.id, s.elements.map((e) => e.elementId)])).toEqual(
    [
      ["a", ["t1"]],
      ["b", ["t2", "chart"]],
    ],
  );
  expect(value.pt.slides[0].elements[0].cells).toHaveLength(6);
  expect(value.pt.slides[1].elements[1].custom.data.values).toHaveLength(1500);
  // 同じテーマはスライドごとに繰り返さず、一度だけ返す。
  expect(value.themes).toHaveLength(1);
  expect(value.pt.slides.every((s: { theme: string }) => s.theme === value.themes[0].id)).toBe(true);
  expect(read({ elementIds: ["t1", "missing"] })).toMatchObject({ isError: true, value: { elementIds: ["missing"] } });
  expect(read({ elementId: "t1", elementIds: ["t2"] }).isError).toBe(true);
});

it("全体・スライドの要約で大きな値を省いたときは、値を読む方法を示す", () => {
  const { read } = setup();
  const chart = read({ slideId: "b" }).value.pt.slides[0].elements.find((e: { elementId: string }) => e.elementId === "chart");
  expect(chart.custom).toMatchObject({ dataChars: expect.any(Number), read: { tool: "read_deck", arguments: { elementIds: ["chart"] } } });
  expect(chart.custom.data).toBeUndefined();
});

it("measures the omitted data of a custom element once across reads and moves", () => {
  const { editor, read } = setup();
  const chart = () => editor.deck.slides[1]!.elements.find((e) => e.id === "chart") as CustomElement;
  const { data, frame } = chart();
  const stringify = vi.spyOn(JSON, "stringify");
  try {
    read({ slideId: "b" });
    expect(
      editor.transact({ operations: [{ type: "setElementProps", elementId: "chart", props: { frame: { ...frame, x: frame.x + 12700 } } }] })
        .ok,
    ).toBe(true);
    // A move keeps the data, so the next reads do not write it out again.
    expect(chart().data).toBe(data);
    read({ slideId: "b" });
    const summary = read({ includePt: true }).value.pt.slides[1].elements.find((e: { elementId: string }) => e.elementId === "chart");
    expect(stringify.mock.calls.filter(([value]) => value === data)).toHaveLength(1);
    expect(summary.custom.dataChars).toBe(JSON.stringify(data).length);
  } finally {
    stringify.mockRestore();
  }
});

it("measures again the data of a prepared proposal that the host froze only on the outside", async () => {
  const { editor, tools } = setup();
  const { proposalId } = toolValue<{ proposalId: string }>(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "Note",
      edits: [{ type: "updateContent", elementId: "note", text: "Updated" }],
    }),
  );
  // The host prepares the preview itself and freezes the chart data only on the outside.
  const values = Array.from({ length: 1500 }, (_, i) => i);
  const proposal = tools.proposal(proposalId);
  const preview = structuredClone(proposal.preview!);
  const chart = preview.slides[1]!.elements.find((e) => e.id === "chart") as CustomElement;
  chart.data = Object.freeze({ values });
  const chartOf = async () => {
    const result = await tools.executeAsync(
      "read_deck",
      { proposalId, slideId: "b" },
      async () => [],
      async () => ({ ...proposal, preview }),
    );
    return toolValue(result).pt.slides[0].elements.find((e: { elementId: string }) => e.elementId === "chart").custom;
  };
  expect((await chartOf()).dataChars).toBe(JSON.stringify({ values }).length);
  values.length = 3;
  expect(await chartOf()).toMatchObject({ data: { values: [0, 1, 2] } });
});

it("要素の一覧とptを両方求めても同じ要素を2回返さず、slidesは目次にする", () => {
  const { read } = setup();
  const both = read({ includeElements: true, includePt: true }).value;
  expect(both.slides[1]).toMatchObject({ id: "b", elementCount: 3 });
  expect(both.slides[1].elements).toBeUndefined();
  expect(both.pt.slides[1].elements).toHaveLength(3);
  // 片方だけなら従来どおり。
  expect(read({ includeElements: true }).value.slides[1].elements).toHaveLength(3);
});

it("要約から既定値の項目を省き、表で揃った書式はcellStyleに一度だけ返す", () => {
  const { read } = setup();
  const [table, note] = read({ elementIds: ["t2", "note"] }).value.pt.slides[0].elements;
  for (const key of ["verticalAlign", "wrap", "spaceBefore", "spaceAfter", "bold", "align", "insets", "fill", "line", "fontTheme"])
    expect(note, key).not.toHaveProperty(key);
  expect(table.cellStyle).toMatchObject({ fontSize: 14 });
  for (const cell of table.cells) expect(cell).not.toHaveProperty("fontSize");
});

it("省いた既定値をread_deckの説明に書き、概要には毎回フォントの一覧を付けない", () => {
  const { read } = setup();
  const description = toolDefinitions().find((d) => d.name === "read_deck")!.description;
  for (const [key, value] of Object.entries(OMITTED_DEFAULTS)) expect(description, key).toContain(`${key}=${value}`);
  expect(read({}).value.fontCatalog).toBeUndefined();
  expect(read({ includeFonts: true }).value.fontCatalog.latin.length).toBeGreaterThan(0);
});

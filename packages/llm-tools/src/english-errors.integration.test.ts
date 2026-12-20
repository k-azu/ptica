import { chartExtension } from "@ptica/extension-chart";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, points, type TextBody } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

// Tool responses must be English, as documented for the MCP interface. Kana indicates leftover Japanese
// messages; user-supplied text in these scenarios is ASCII.
const japanese = /[\p{Script=Hiragana}\p{Script=Katakana}]/u;
const measure = (_deck: unknown, body: TextBody, width: number) => {
  const size = body.paragraphs[0]!.endStyle.size / 100;
  return { width: body.wrap ? width : points(size * 4), height: points(size * 1.2 * body.paragraphs.length) };
};

function setup() {
  const editor = new Editor(createEmptyDeck(), { extensions: chartExtension.model });
  const tools = createDeckTools(editor, { measureText: measure });
  const propose = (baseVersion: number, edits: unknown[]) => tools.execute("propose_edits", { baseVersion, label: "edit", edits });
  return { editor, tools, propose };
}

it("reports invalid layouts in English", () => {
  const { editor, propose } = setup();
  const result = propose(editor.version, [
    {
      type: "composeSlide",
      id: "s",
      layout: { type: "columns", widths: [1, 2, 3], children: [{ type: "text", id: "a", text: "A", fontSize: 20 }] },
    },
  ]);
  expect(result.isError).toBe(true);
  expect(toolError(result).error).toContain("The number of widths must match the number of children.");
  expect(result.content).not.toMatch(japanese);
});

it("reports conflicts with concurrent edits in English", () => {
  const { editor, tools, propose } = setup();
  const created = propose(editor.version, [
    { type: "addSlide", id: "s" },
    { type: "addContent", slideId: "s", content: { type: "text", id: "t", text: "Hello", width: 100, fontSize: 14 } },
  ]);
  expect(tools.accept(toolValue(created).proposalId).ok).toBe(true);
  const base = editor.version;
  expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "t" }], origin: "user" }).ok).toBe(true);

  const result = propose(base, [{ type: "updateContent", elementId: "t", fontSize: 20 }]);
  expect(result.isError).toBe(true);
  const body = toolError<{ conflicts: { code: string; message: string }[] }>(result);
  expect(body.conflicts.map((c) => [c.code, c.message])).toEqual([
    ["target-deleted", expect.stringMatching(/^Element t\b.* was deleted concurrently\.$/)],
  ]);
  expect(result.content).not.toMatch(japanese);
});

it("reports invalid extension input in English", () => {
  const { editor, propose } = setup();
  const result = propose(editor.version, [
    { type: "addSlide", id: "s" },
    {
      type: "addContent",
      slideId: "s",
      content: {
        type: "custom",
        extension: "ptica.chart",
        id: "chart",
        x: 0,
        y: 0,
        width: 300,
        height: 200,
        input: { kind: "bar", title: "", categories: ["A"], series: [{ name: "B", values: [1], color: "accent1" }] },
      },
    },
  ]);
  expect(result.isError).toBe(true);
  expect(toolError(result).error).toContain("(accepted shape:");
  expect(result.content).not.toMatch(japanese);
});

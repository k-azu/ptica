import { createEmptyDeck, Editor } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import * as definitions from "./definitions.ts";
import { createDeckTools } from "./index.ts";

vi.mock("./definitions.ts", async (importOriginal) => {
  const original = await importOriginal<typeof import("./definitions.ts")>();
  return { ...original, toolDefinitions: vi.fn(original.toolDefinitions) };
});

it("builds the tool definitions on first use and shares them with the unknown tool error", () => {
  const build = vi.mocked(definitions.toolDefinitions);
  build.mockClear();
  const tools = createDeckTools(new Editor(createEmptyDeck()));
  expect(build).not.toHaveBeenCalled();
  const unknown = tools.execute("missing_tool", {});
  const first = tools.definitions;
  expect(tools.definitions).toBe(first);
  expect(build).toHaveBeenCalledTimes(1);
  expect(unknown.isError).toBe(true);
  expect(JSON.parse(unknown.content as string).tools).toEqual(first.map((tool) => tool.name));
});

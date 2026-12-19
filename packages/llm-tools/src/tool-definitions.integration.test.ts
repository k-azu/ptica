import { createEmptyDeck, Editor } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { createDeckTools } from "./index.ts";

it("builds the tool definitions on first use and shares them with the unknown tool error", () => {
  const editor = new Editor(createEmptyDeck());
  // The definitions list the commands of the host's registry, so each build asks the registry for them once.
  const commands = vi.spyOn(editor.extensions, "commands");
  const tools = createDeckTools(editor);
  expect(commands).not.toHaveBeenCalled();
  const unknown = tools.execute("missing_tool", {});
  const first = tools.definitions;
  expect(tools.definitions).toBe(first);
  expect(commands).toHaveBeenCalledTimes(1);
  expect(unknown.isError).toBe(true);
  const body = JSON.parse(unknown.content as string);
  expect(body.code).toBe("unknown-tool");
  expect(body.tools).toEqual(first.map((tool) => tool.name));
});

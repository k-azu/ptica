// Each tool checks its input against the schema that its definition publishes, so an agent that follows the definition
// is never refused, and input that the definition forbids is refused as invalid-input.
import { Editor, ExtensionRegistry } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { Ajv2020 } from "ajv/dist/2020.js";
import Type from "typebox";
import { expect, it } from "vitest";
import { toolError } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"));
  const extensions = new ExtensionRegistry({
    commands: [
      {
        name: "test.addSlide",
        description: "Add a slide",
        schema: Type.Object({ id: Type.String() }),
        execute: (current, args) => [
          { type: "insertSlide", index: current.slides.length, slide: createSlide((args as { id: string }).id) },
        ],
      },
    ],
  });
  const editor = new Editor(deck, { extensions });
  return { editor, tools: createDeckTools(editor) };
}

it("refuses a change ID that the published schema forbids", () => {
  const { tools } = setup();
  const ajv = new Ajv2020({ strict: false });
  const inputs = {
    edit_deck: (changeId: string) => ({
      baseVersion: 0,
      title: "Notes",
      changeId,
      edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "n" }],
    }),
    run_extension_command: (changeId: string) => ({
      baseVersion: 0,
      command: "test.addSlide",
      arguments: { id: "s2" },
      title: "Add",
      changeId,
    }),
    revert_change: (changeId: string) => ({ changeId }),
  };
  for (const [name, input] of Object.entries(inputs)) {
    const published = ajv.compile(tools.definitions.find((d) => d.name === name)!.input_schema);
    for (const changeId of ["", "c 1"]) {
      expect(published(input(changeId)), `${name} ${JSON.stringify(changeId)}`).toBe(false);
      const result = tools.execute(name, input(changeId));
      expect(result.isError).toBe(true);
      expect(toolError(result), `${name} ${JSON.stringify(changeId)}`).toMatchObject({
        code: "invalid-input",
        diagnostics: expect.arrayContaining([expect.objectContaining({ path: ["changeId"] })]),
      });
    }
    // An ID of the published form reaches the lookup of the change.
    expect(published(input("c9"))).toBe(true);
    expect(toolError(tools.execute(name, input("c9"))).code).toBe("change-unknown");
  }
});

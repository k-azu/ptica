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

it("refuses a proposalId that the published schema forbids, as read_deck does", () => {
  const { tools } = setup();
  const ajv = new Ajv2020({ strict: false });
  const inputs = {
    propose_edits: (proposalId: string) => ({
      baseVersion: 0,
      label: "Notes",
      proposalId,
      edits: [{ type: "setSpeakerNotes", slideId: "s1", text: "n" }],
    }),
    propose_extension: (proposalId: string) => ({
      baseVersion: 0,
      command: "test.addSlide",
      arguments: { id: "s2" },
      label: "Add",
      proposalId,
    }),
    read_deck: (proposalId: string) => ({ proposalId }),
  };
  for (const [name, input] of Object.entries(inputs)) {
    const published = ajv.compile(tools.definitions.find((d) => d.name === name)!.input_schema);
    for (const proposalId of ["", "p 1"]) {
      expect(published(input(proposalId)), `${name} ${JSON.stringify(proposalId)}`).toBe(false);
      const result = tools.execute(name, input(proposalId));
      expect(result.isError).toBe(true);
      expect(toolError(result), `${name} ${JSON.stringify(proposalId)}`).toMatchObject({
        code: "invalid-input",
        diagnostics: expect.arrayContaining([expect.objectContaining({ path: ["proposalId"] })]),
      });
    }
    // An ID of the published form reaches the proposal lookup.
    expect(published(input("p9"))).toBe(true);
    expect(toolError(tools.execute(name, input("p9"))).code).toBe("proposal-unknown");
  }
});

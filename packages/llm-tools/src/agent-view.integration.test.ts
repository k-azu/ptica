// What an agent knows of the document it edits. The person edits it at the same time, and most results name a version
// without showing what the person changed. An edit of content that no result has shown is refused until the agent reads it.
import {
  createDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type Operation,
  type SlideElement,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

const plainText = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
const IDS = ["a", "b", "c", "d", "e", "f"];

/** Slides s0 and s1 with the texts a to c and d to f. The agent has read the deck. */
function setup() {
  const deck = createDeck();
  deck.slides = [0, 1].map((s) =>
    createSlide(
      `s${s}`,
      IDS.slice(s * 3, s * 3 + 3).map((id, i) => createTextBox(id, createFrame(0, i * 900000, 3000000, 600000), plainText(`${id}0`))),
    ),
  );
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const read = (input: object = {}): number => toolValue(tools.execute("read_deck", input)).version;
  const edit = (baseVersion: number, edits: unknown[]) => tools.execute("edit_deck", { baseVersion, title: "Rewrite", edits });
  const write = (baseVersion: number, elementId: string, text: string) => edit(baseVersion, [{ type: "setPlainText", elementId, text }]);
  const person = (...operations: Operation[]) => expect(editor.transact({ operations }).ok).toBe(true);
  const type = (elementId: string, text: string) => person({ type: "setElementProps", elementId, props: { text: plainText(text) } });
  read();
  return { editor, tools, read, edit, write, person, type };
}
const text = (editor: Editor, id: string) => {
  const element = editor.deck.slides.flatMap((slide) => slide.elements).find((element) => element.id === id);
  return element?.type === "shape" ? element.text!.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join("") : "";
};
const reads = (result: ReturnType<ReturnType<typeof setup>["edit"]>) =>
  (toolError(result) as unknown as { read: { tool: string; arguments: object }[] }).read;

it("refuses an edit of what the person changed, also on the version that a merged write returned, until the agent reads it", () => {
  const { editor, tools, write, type } = setup();
  type("b", "person");
  const { version } = toolValue(write(0, "a", "agent"));
  const refused = write(version, "b", "b0, polished");
  expect(toolError(refused)).toMatchObject({
    code: "edit-conflict",
    version,
    conflicts: [{ code: "concurrent-edit", target: "element:b", operation: { elementId: "b" } }],
  });
  expect(text(editor, "b")).toBe("person");
  // It goes on with what it wrote itself, and after the reads that the error lists with the rest.
  expect(write(version, "a", "agent again").isError).toBe(false);
  expect(reads(refused)).toEqual([{ tool: "read_deck", arguments: { elementIds: ["b"] } }]);
  for (const { tool, arguments: input } of reads(refused)) tools.execute(tool, input);
  expect(write(editor.version, "b", "person, polished").isError).toBe(false);
  expect(text(editor, "b")).toBe("person, polished");
});

it("does not take the version of a result that shows no content for a read", () => {
  const { editor, tools, read, write, type } = setup();
  toolValue(write(0, "a", "agent"));
  type("b", "person");
  const code = (version: number) => toolError(write(version, "b", "b0, polished")).code;
  expect(code(editor.version)).toBe("edit-conflict");
  expect(code(read())).toBe("edit-conflict");
  expect(code(read({ slideId: "s1" }))).toBe("edit-conflict");
  tools.shown({ version: editor.version, deck: editor.deck }, ["s1"]);
  expect(code(editor.version)).toBe("edit-conflict");
  expect(text(editor, "b")).toBe("person");
});

it.each([
  ["the element", { elementIds: ["b"] }],
  ["its slide", { slideId: "s0" }],
  ["all elements", { includePt: true }],
])("takes a read of %s for a read of what the person changed there", (_, input) => {
  const { read, write, type } = setup();
  type("b", "person");
  expect(write(read(input), "b", "person, polished").isError).toBe(false);
});

it("shows the changed background in the read recommended after a slide conflict", () => {
  const { editor, tools, edit, person } = setup();
  const paint = (value: string): Operation => ({
    type: "setSlideProps",
    slideId: "s0",
    props: { background: { kind: "solid", color: { kind: "rgb", value } } },
  });
  person(paint("AC1234"), { type: "setSlideProps", slideId: "s0", props: { hidden: true } });
  const retry = () => edit(editor.version, [paint("11BBAA")]);
  const [read] = reads(retry());
  const result = toolValue(tools.execute(read!.tool, read!.arguments));
  expect(result.pt.slides[0]).toMatchObject({ background: editor.deck.slides[0]!.background, hidden: true });
  expect(retry().isError).toBe(false);
});

it("takes a picture of a slide for a read of its elements but not of its notes, and not of what changed since", () => {
  const { editor, tools, edit, write, person, type } = setup();
  type("b", "person");
  person({ type: "setSlideProps", slideId: "s0", props: { notes: "person" } });
  const drawn = { version: editor.version, deck: editor.deck };
  type("c", "person");
  tools.shown(drawn, ["s0"]);
  // The document has moved on, and the version of the picture is still a base.
  expect(write(drawn.version, "b", "person, polished").isError).toBe(false);
  expect(toolError(write(drawn.version, "c", "c0, polished")).code).toBe("edit-conflict");
  const notes = edit(editor.version, [{ type: "setSpeakerNotes", slideId: "s0", text: "agent" }]);
  expect(reads(notes)).toEqual([{ tool: "read_deck", arguments: { slideId: "s0" } }]);
  expect(editor.deck.slides[0]!.notes).toBe("person");
});

it("asks for the cells that a read of all slides leaves out", () => {
  const { editor, read, write, edit, person } = setup();
  const table = createTable("table", createFrame(0, 3000000, 3000000, 900000), 1, 1);
  person({ type: "insertElement", slideId: "s0", parentId: null, index: 3, element: table });
  person({ type: "setElementProps", elementId: "table", props: { cells: [{ ...table.cells[0]!, text: plainText("person") }] } });
  const cell = { type: "setPlainText", elementId: "table", cellId: table.cells[0]!.id, text: "agent" };
  const refused = edit(read({ includePt: true }), [cell]);
  expect(reads(refused)).toEqual([{ tool: "read_deck", arguments: { elementIds: ["table"] } }]);
  expect(edit(read({ elementIds: ["table"] }), [cell]).isError).toBe(false);
  expect(write(editor.version, "a", "agent").isError).toBe(false);
});

it("refuses to delete a slide with an element that the person added there", () => {
  const { editor, edit, write, person } = setup();
  const added: SlideElement = createTextBox("added", createFrame(0, 0, 3000000, 600000), plainText("person"));
  person({ type: "insertElement", slideId: "s1", parentId: null, index: 3, element: added });
  const { version } = toolValue(write(0, "a", "agent"));
  expect(toolError(edit(version, [{ type: "deleteSlide", slideId: "s1" }])).code).toBe("edit-conflict");
  expect(editor.deck.slides).toHaveLength(2);
});

it("asks for the designs and the settings of the deck where the person changed those", () => {
  const { editor, read, edit, person } = setup();
  const named = (name: string) => ({
    masters: { type: "setDeckProps" as const, props: { masters: editor.deck.masters!.map((master) => ({ ...master, name })) } },
    theme: { type: "setDeckProps" as const, props: { theme: { ...editor.deck.theme, name } } },
  });
  person(named("person").masters, named("person").theme);
  const { masters, theme } = named("agent");
  expect(reads(edit(editor.version, [theme]))).toEqual([{ tool: "read_deck", arguments: {} }]);
  expect(edit(read(), [theme]).isError).toBe(false);
  expect(reads(edit(editor.version, [masters]))).toEqual([{ tool: "read_deck", arguments: { includeDesigns: true } }]);
  expect(edit(read({ includeDesigns: true }), [masters]).isError).toBe(false);
});

it("refuses nothing when the person takes back their own change", () => {
  const { editor, write, type } = setup();
  type("b", "person");
  const { version } = toolValue(write(0, "a", "agent"));
  type("b", "b0");
  expect(text(editor, "b")).toBe("b0");
  expect(write(version, "b", "agent").isError).toBe(true); // It was written for a version with the person's text.
  expect(write(editor.version, "b", "agent").isError).toBe(false);
});

it("never writes over what the person changed and no result has shown, in random histories", () => {
  let seed = 7;
  const random = (n: number) => {
    seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff;
    return (seed >>> 8) % n;
  };
  let [refused, written] = [0, 0];
  for (let run = 0; run < 40; run++) {
    const { editor, tools, write, type } = setup();
    let version = 0;
    /** What the agent takes each text to be. */
    const known = new Map(IDS.map((id) => [id, text(editor, id)]));
    const read = (input: object) => {
      const { content } = tools.execute("read_deck", input);
      version = JSON.parse(content).version;
      for (const id of IDS) if (content.includes(`"${text(editor, id)}"`)) known.set(id, text(editor, id));
    };
    for (let i = 0; i < 16; i++) {
      const id = IDS[random(IDS.length)]!;
      const action = random(10);
      if (action < 3) type(id, `person ${run}.${i}`);
      else if (action === 3) editor.undo();
      else if (action === 4) read([{}, { slideId: "s0" }, { elementIds: [id] }, { includePt: true }][random(4)]!);
      else {
        const current = text(editor, id);
        const result = write(version, id, `agent ${run}.${i}`);
        if (!result.isError) {
          written++;
          expect(known.get(id)).toBe(current);
          version = toolValue(result).version;
        } else {
          refused++;
          for (const { arguments: input } of reads(result)) read(input);
          expect(known.get(id)).toBe(current);
          version = toolValue(write(version, id, `agent ${run}.${i}`)).version;
        }
        known.set(id, text(editor, id));
      }
    }
  }
  // The histories reach both.
  expect(refused).toBeGreaterThan(20);
  expect(written).toBeGreaterThan(100);
});

it("refuses extra operations from host.measure when they would overwrite an unseen change", async () => {
  const { editor, tools, type } = setup();
  type("b", "person");
  const result = await tools.executeAsync(
    "edit_deck",
    { baseVersion: 0, title: "Measure reflow", edits: [{ type: "setPlainText", elementId: "a", text: "agent" }] },
    {
      measure: async () => [{ type: "setElementProps", elementId: "b", props: { frame: createFrame(0, 1200000, 3000000, 600000) } }],
    },
  );
  expect(result.isError).toBe(true);
  expect(toolError(result).code).toBe("edit-conflict");
  expect(toolError(result).conflicts).toEqual([expect.objectContaining({ target: "element:b" })]);
  expect(text(editor, "a")).toBe("a0");
});

it("tracks unseen changes from the version an async read actually showed when the person reverts in between", () => {
  const { editor, tools, type, write } = setup();
  type("b", "b1");
  const shownVersion = { version: editor.version, deck: editor.deck };
  // Before the async read reports back, the person reverts b to b0.
  type("b", "b0");
  tools.shown(shownVersion, ["s0"]);
  // The agent saw b="b1", not b="b0", so editing b at the latest version must still conflict.
  const result = write(editor.version, "b", "agent");
  expect(result.isError).toBe(true);
  expect(toolError(result).code).toBe("edit-conflict");
});

it("does not take the agent's own write for an unseen change when an older picture arrives after it", () => {
  const { editor, tools, type, write } = setup();
  const drawn = { version: editor.version, deck: editor.deck };
  expect(write(drawn.version, "a", "agent").isError).toBe(false);
  tools.shown(drawn, ["s0"]);
  expect(write(editor.version, "a", "agent again").isError).toBe(false);
  // What the person makes of it after the write is unseen all the same.
  type("a", "person");
  tools.shown(drawn, ["s0"]);
  expect(toolError(write(editor.version, "a", "agent once more")).code).toBe("edit-conflict");
  expect(text(editor, "a")).toBe("person");
});

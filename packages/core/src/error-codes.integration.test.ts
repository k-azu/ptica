// A host branches on the code of an error from the core, not on its message. Each error below was a plain Error before.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type Deck,
  defineCommand,
  Editor,
  ExtensionRegistry,
  migrateDeck,
  OperationError,
  type Proposal,
  replaceMatches,
  type TransactionResult,
} from "@ptica/core/app-api";
import Type from "typebox";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });

it("throws the OperationError class that drawingml defines, so that every package throws one class", async () => {
  expect(OperationError).toBe((await import("@ptica/drawingml")).OperationError);
});

it("names the code of a document that migrateDeck cannot read", () => {
  expect(() => migrateDeck({ ...createEmptyDeck(), schemaVersion: 999 })).toThrow(coded("unsupported-schema-version"));
  expect(() => migrateDeck({ ...createEmptyDeck(), schemaVersion: "9" })).toThrow(coded("unsupported-schema-version"));
  expect(() => migrateDeck(null)).toThrow(coded("unsupported-schema-version"));

  const current = { ...createEmptyDeck(), slides: [{ id: "s" }] };
  expect(() => migrateDeck(current)).toThrow(coded("invalid-document"));
  const table = createEmptyDeck();
  table.slides.push(createSlide("s", [{ type: "table" } as never]));
  expect(() => migrateDeck({ ...table, schemaVersion: 1 })).toThrow(coded("invalid-document"));
  const asset = { ...createEmptyDeck(), schemaVersion: 8, assets: [{ id: "..", kind: "image" }] };
  expect(() => migrateDeck(asset)).toThrow(coded("invalid-document"));
  // The message keeps its wording, so a host that shows it shows the same text.
  expect(() => migrateDeck({ ...createEmptyDeck(), schemaVersion: 999 })).toThrow("Unsupported document schema version.");
});

it("names the code of a replacement that replaceMatches refuses", () => {
  expect(() => replaceMatches(createEmptyDeck(), [], "two\nlines")).toThrow(coded("invalid-replacement"));
});

it("names the code of a document that an editor refuses to open", async () => {
  const invalid = { ...createEmptyDeck(), slides: [{ id: "s" }] } as unknown as Deck;
  expect(() => new Editor(invalid)).toThrow(coded("invalid-document"));
  await expect(Editor.create(invalid, { yieldControl: async () => {} })).rejects.toMatchObject({ code: "invalid-document" });

  const cyclic = createEmptyDeck();
  const group = createGroup("g", [createShape("a", "rect", createFrame(0, 0, 10, 10))]);
  group.children.push(group);
  cyclic.slides.push(createSlide("s", [group]));
  expect(() => new Editor(cyclic)).toThrow(coded("invalid-document"));
  await expect(Editor.create(cyclic, { yieldControl: async () => {} })).rejects.toMatchObject({ code: "invalid-document" });
});

it("names a code for an error that an extension command throws without one, and keeps the code it names", () => {
  const extensions = new ExtensionRegistry({
    commands: [
      defineCommand({
        name: "test.plain",
        description: "Throws a plain error.",
        schema: Type.Object({}),
        execute() {
          throw new Error("The workbook cannot change.");
        },
      }),
      defineCommand({
        name: "test.coded",
        description: "Throws a coded error.",
        schema: Type.Object({}),
        execute() {
          throw new OperationError("not-found", "Nothing to edit.");
        },
      }),
    ],
  });
  const editor = new Editor(createEmptyDeck(), { extensions });
  expect(() => editor.command("test.plain", {})).toThrow(coded("extension-command"));
  expect(() => editor.command("test.plain", {})).toThrow(/^The workbook cannot change\.$/);
  expect(() => editor.command("test.coded", {})).toThrow(coded("not-found"));
});

it("names the code of an extension definition that a registry refuses", () => {
  const schema = Type.Object({});
  const element = { id: "test.widget", version: 1, schema };
  const group = { id: "test.group", version: 1, validate: () => [] };
  const create = { description: "A widget.", schema, build: () => ({ data: {} }) };
  const refused = (options: ConstructorParameters<typeof ExtensionRegistry>[0]) => () => new ExtensionRegistry(options);
  expect(refused({ elements: [{ ...element, id: "1-widget" }] })).toThrow(coded("invalid-id"));
  expect(refused({ elements: [element, element] })).toThrow(coded("duplicate-id"));
  expect(refused({ elements: [element], groups: [{ ...group, id: element.id }] })).toThrow(coded("duplicate-id"));
  expect(refused({ elements: [{ ...element, version: -1 }] })).toThrow(coded("extension-definition"));
  expect(refused({ groups: [{ ...group, version: 1.5 }] })).toThrow(coded("extension-definition"));
  expect(refused({ elements: [{ ...element, create: { ...create, aspectRatio: 0 } }] })).toThrow(coded("extension-definition"));
  expect(refused({ elements: [{ ...element, create: { ...create, aspectRatio: 2, defaultWidth: 0.5 } }] })).toThrow(
    coded("extension-definition"),
  );
});

it("names the code of an Editor subclass whose accept does not delegate to super.accept", () => {
  class Copying extends Editor {
    override accept(proposal: Proposal): TransactionResult {
      return super.accept({ ...proposal });
    }
  }
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 10, 10))]));
  const editor = new Copying(deck);
  const proposal = editor.propose({ baseVersion: 0, operations: [{ type: "setElementProps", elementId: "a", props: { name: "x" } }] });
  expect(() => editor.acceptWithCommit(proposal, () => {})).toThrow(coded("invalid-override"));
});

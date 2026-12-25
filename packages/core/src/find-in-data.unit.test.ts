// Find and replace in the data of custom elements, whose texts their extension names with mapText.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createSlide,
  defineCustomElement,
  Editor,
  ExtensionRegistry,
  findText,
  replaceMatches,
} from "@ptica/core/app-api";
import Type from "typebox";
import { expect, it, vi } from "vitest";

const schema = Type.Object({ title: Type.String({ maxLength: 8 }), lines: Type.Array(Type.String()) });
const definition = defineCustomElement({
  id: "test:list",
  version: 1,
  schema,
  create: { description: "", schema, build: (data) => ({ data }) },
  mapText: (data, map) => ({ title: map(data.title), lines: data.lines.map((line) => map(line)) }),
});
const extensions = new ExtensionRegistry({ elements: [definition] });
const list = (id: string, title: string, ...lines: string[]) =>
  extensions.createElement("test:list", id, { title, lines }, createFrame(0, 0, 1000, 1000));

function open() {
  const deck = createEmptyDeck();
  deck.slides = [
    { ...createSlide("one", [list("a", "sales", "no", "Sales of sales")]), notes: "sales" },
    createSlide("two", [createGroup("group", [list("b", "x", "sales")])]),
  ];
  return new Editor(deck, { extensions });
}
const dataOf = (editor: Editor) => {
  const [one, two] = editor.deck.slides;
  const group = two!.elements[0]!;
  return [one!.elements[0], group.type === "group" ? group.children[0] : undefined].map((el) => el?.type === "custom" && el.data);
};

it("finds the texts in the order of the extension, also inside a group, and before the notes", () => {
  const { deck } = open();
  const found = findText(deck, "sales", {}, extensions);
  expect(found.map((m) => [m.elementId ?? "notes", m.dataText, m.from, m.to, m.text])).toEqual([
    ["a", 0, 0, 5, "sales"],
    ["a", 2, 0, 5, "Sales"],
    ["a", 2, 9, 14, "sales"],
    ["notes", undefined, 0, 5, "sales"],
    ["b", 1, 0, 5, "sales"],
  ]);
  expect(findText(deck, "sales", { matchCase: true }, extensions)).toHaveLength(4);
  // A caller that cannot replace in the data does not get it.
  expect(findText(deck, "sales").map((m) => m.elementId ?? "notes")).toEqual(["notes"]);
});

it("replaces one of them or all, as one step to undo", () => {
  const editor = open();
  const { deck } = editor;
  const found = findText(deck, "sales", {}, extensions);
  editor.transact({ operations: replaceMatches(deck, [found[2]!], "cost", extensions) });
  expect(dataOf(editor)[0]).toEqual({ title: "sales", lines: ["no", "Sales of cost"] });
  editor.undo();
  editor.transact({ operations: replaceMatches(deck, found, "profits", extensions) });
  expect(dataOf(editor)).toEqual([
    { title: "profits", lines: ["no", "profits of profits"] },
    { title: "x", lines: ["profits"] },
  ]);
  expect(editor.deck.slides[0]!.notes).toBe("profits");
  editor.undo();
  expect(editor.deck).toEqual(deck);
});

it("changes nothing when the data does not take the new text", () => {
  const editor = open();
  const { deck } = editor;
  const operations = replaceMatches(deck, findText(deck, "sales", {}, extensions), "far too long", extensions);
  expect(editor.transact({ operations })).toMatchObject({ ok: false, errors: [{ code: "extension-data" }] });
  expect(editor.deck).toBe(deck);
});

it("passes over an element whose extension is not there, names no texts, or fails", () => {
  const { deck } = open();
  const failing = vi.fn(() => {
    throw new Error("crash");
  });
  for (const elements of [
    [],
    [{ ...definition, mapText: undefined! }],
    [{ ...definition, mapText: failing }],
    [{ ...definition, version: 2 }],
  ]) {
    const other = new ExtensionRegistry({ elements });
    expect(findText(deck, "sales", {}, other).map((m) => m.elementId ?? "notes")).toEqual(["notes"]);
  }
  expect(failing).toHaveBeenCalled();
  expect(() => replaceMatches(deck, findText(deck, "sales", {}, extensions), "cost")).toThrow(
    expect.objectContaining({ code: "extension-data" }),
  );
});

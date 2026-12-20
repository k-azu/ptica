import {
  type CustomElement,
  createDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  customElements,
  duplicateElements,
  Editor,
  ExtensionRegistry,
  groupElements,
  moveBy,
  type Operation,
  OperationError,
  type OperationOf,
  pasteElements,
} from "@ptica/core/engine";
import Type from "typebox";
import { describe, expect, it } from "vitest";

const schema = Type.Object({ value: Type.Number() }, { additionalProperties: false });
const element = (): CustomElement => ({
  type: "custom",
  id: "custom",
  name: "独自",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000, 1000),
  extension: "test:card",
  dataVersion: 1,
  data: { value: 1 },
  references: { assets: {}, elements: {} },
});
function deck() {
  const value = createDeck();
  value.slides.push(createSlide("s", [element()]));
  return value;
}
const registry = () => new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema }] });
const edit = (value: number): OperationOf<"setCustomData"> => ({
  type: "setCustomData",
  elementId: "custom",
  dataVersion: 1,
  data: { value },
});
it("keeps custom data edits immutable and atomic, merges them with other targets and conflicts on the same element", () => {
  const editor = new Editor(deck(), { extensions: registry() });
  const initial = editor.deck;
  const p = editor.propose({ baseVersion: 0, operations: [edit(2)] });
  expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "Memo" } }] }).ok).toBe(true);
  expect(editor.accept(p).ok).toBe(true);
  const final = editor.deck;
  editor.undo();
  editor.undo();
  expect(editor.deck).toEqual(initial);
  editor.redo();
  editor.redo();
  expect(editor.deck).toEqual(final);
  const moved = editor.propose({ baseVersion: editor.version, operations: [edit(3)] });
  expect(editor.transact({ operations: moveBy(editor.deck, ["custom"], 10, 20) }).ok).toBe(true);
  expect(editor.accept(moved)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
  const conflict = editor.propose({ baseVersion: editor.version, operations: [edit(3)] });
  editor.transact({ operations: [edit(4)] });
  const before = editor.deck;
  expect(editor.accept(conflict)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
  expect(editor.deck).toBe(before);
  expect(editor.transact({ operations: [edit(5), { ...edit(6), data: { value: "不正" } }] })).toMatchObject({
    ok: false,
    errors: [{ code: "extension-data" }],
  });
  expect(editor.deck).toBe(before);
});
it("未登録と未来版のデータは保持し、移動できるが独自データの変更は拒否する", () => {
  for (const future of [false, true]) {
    const source = deck();
    if (future) (source.slides[0]!.elements[0] as CustomElement).dataVersion = 9;
    const editor = new Editor(source, { extensions: future ? registry() : new ExtensionRegistry() });
    expect(editor.extensions.diagnostics(editor.deck)[0]!.severity).toBe("warning");
    expect(editor.transact({ operations: moveBy(editor.deck, ["custom"], 10, 10) }).ok).toBe(true);
    const before = editor.deck;
    expect(editor.transact({ operations: [edit(3)] })).toMatchObject({ ok: false, errors: [{ code: "extension-readonly" }] });
    expect(editor.deck).toBe(before);
  }
});
it("登録・移行・能力照合の失敗は入力を変更しない", () => {
  expect(
    () =>
      new ExtensionRegistry({
        elements: [
          { id: "test:card", version: 1, schema },
          { id: "test:card", version: 2, schema },
        ],
      }),
  ).toThrow(/duplicate/);
  expect(() => registry().assertCapabilities([])).toThrow(/different extension/);
  expect(() => registry().assertCapabilities(registry().capabilities())).not.toThrow();
  const source = deck();
  (source.slides[0]!.elements[0] as CustomElement).dataVersion = 0;
  const before = JSON.stringify(source);
  const extensions = new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema, migrate: () => ({ value: 5 }) }] });
  expect((new Editor(source, { extensions }).deck.slides[0]!.elements[0] as CustomElement).data).toEqual({ value: 5 });
  expect(JSON.stringify(source)).toBe(before);
  const broken = new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema, migrate: () => ({ value: "不正" }) }] });
  expect(() => new Editor(source, { extensions: broken })).toThrow(/Invalid migrated extension data/);
});
it("複数の導出を登録順に一度実行し同じ履歴に入れる。例外で全体を取り消す", () => {
  const calls: string[] = [];
  const extensions = new ExtensionRegistry({
    elements: [{ id: "test:card", version: 1, schema }],
    hooks: [
      {
        id: "first",
        deriveOperations: () => {
          calls.push("first");
          return [edit(2)];
        },
      },
      {
        id: "second",
        deriveOperations: (d) => {
          calls.push("second");
          expect((d.slides[0]!.elements[0] as CustomElement).data).toEqual({ value: 2 });
          return [edit(3)];
        },
      },
    ],
  });
  const editor = new Editor(deck(), { extensions });
  const before = editor.deck;
  expect(editor.transact({ operations: moveBy(editor.deck, ["custom"], 1, 1) }).ok).toBe(true);
  expect(calls).toEqual(["first", "second"]);
  editor.undo();
  expect(editor.deck).toEqual(before);
  expect(calls).toHaveLength(2);
  const fail = new Editor(deck(), {
    extensions: new ExtensionRegistry({
      elements: [{ id: "test:card", version: 1, schema }],
      hooks: [
        {
          id: "bad",
          deriveOperations: () => {
            throw new Error("停止");
          },
        },
      ],
    }),
  });
  const original = fail.deck;
  expect(fail.transact({ operations: [edit(2)] })).toMatchObject({ ok: false, errors: [{ code: "derived-operation" }] });
  expect(fail.deck).toBe(original);
  expect(fail.canUndo).toBe(false);
});
it("gives the host's derive the document after the extensions' operations and places its invalid operations after theirs", () => {
  const value = (d: Parameters<typeof customElements>[0]) => (customElements(d)[0]!.data as { value: number }).value;
  const extensions = new ExtensionRegistry({
    elements: [{ id: "test:card", version: 1, schema }],
    hooks: [{ id: "first", deriveOperations: (d) => (value(d) === 1 ? [edit(2)] : []) }],
  });
  const seen: number[] = [];
  const editor = new Editor(deck(), {
    extensions,
    deriveOperations: (d) => {
      seen.push(value(d));
      return [];
    },
  });
  expect(editor.transact({ operations: moveBy(editor.deck, ["custom"], 1, 1) }).ok).toBe(true);
  expect(seen).toEqual([2]);
  const invalid = { type: "renameElement", elementId: "custom" } as unknown as Operation;
  const failing = new Editor(deck(), {
    extensions,
    deriveOperations: () => [{ type: "setElementProps", elementId: "custom", props: { name: "Card" } }, invalid],
  });
  // The extension's operation comes first among the derived operations, so the host's second is the third.
  expect(failing.transact({ operations: moveBy(failing.deck, ["custom"], 1, 1) })).toMatchObject({
    ok: false,
    errors: [{ code: "invalid-operation", path: ["operations", 2, "type"] }],
  });
});
it("Commandの引数検証と再入禁止を守る", () => {
  let editor: Editor;
  const extensions = new ExtensionRegistry({
    elements: [{ id: "test:card", version: 1, schema }],
    commands: [
      {
        name: "test.change",
        description: "変更",
        schema,
        execute: () => {
          try {
            editor.transact({ operations: [edit(8)] });
          } catch {}
          return [edit(2)];
        },
      },
    ],
  });
  editor = new Editor(deck(), { extensions });
  const before = editor.deck;
  expect(() => editor.command("test.change", { value: "不正" })).toThrow(expect.objectContaining({ code: "extension-input" }));
  expect(() => editor.command("test.change", { value: 1 })).toThrow(/reentrant/);
  expect(editor.deck).toBe(before);
});
it("独自要素の参照先削除を拒否する", () => {
  const source = deck();
  source.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  (source.slides[0]!.elements[0] as CustomElement).references.assets.picture = "image";
  const editor = new Editor(source, { extensions: registry() });
  expect(editor.transact({ operations: [{ type: "deleteAsset", assetId: "image" }] })).toMatchObject({
    ok: false,
    errors: [{ code: "missing-asset" }],
  });
});

it("未登録要素も複製・グループ化・別文書への貼付で明示した参照を維持する", () => {
  const source = deck();
  const first = source.slides[0]!.elements[0] as CustomElement;
  const second = { ...element(), id: "target" };
  source.slides[0]!.elements.push(second);
  first.references.elements.target = second.id;
  first.references.assets.image = "image";
  source.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const editor = new Editor(source);
  expect(editor.transact({ operations: duplicateElements(editor.deck, ["custom", "target"]) }).ok).toBe(true);
  const copies = customElements(editor.deck).filter((e) => e.id.includes("copy"));
  expect(copies[0]!.references.elements.target).toBe(copies[1]!.id);
  expect(
    editor.transact({
      operations: groupElements(
        editor.deck,
        copies.map((e) => e.id),
        "group",
      ),
    }).ok,
  ).toBe(true);
  editor.undo();
  editor.undo();
  expect(editor.deck).toEqual(source);
  const destination = createDeck();
  destination.slides.push(createSlide("dest"));
  const pasted = pasteElements(destination, "dest", source, ["custom", "target"]);
  const target = new Editor(destination);
  expect(target.transact({ operations: pasted.operations }).ok).toBe(true);
  const result = customElements(target.deck);
  expect(result[0]!.references.elements.target).toBe(result[1]!.id);
  expect(pasted.assetIds[result[0]!.references.assets.image!]).toBe("image");
  expect(result[0]!.data).toEqual(first.data);
});

it("後続の導出へ渡す文書を凍結してもフックの返した値は凍結しない", () => {
  const operation = edit(2);
  const extensions = new ExtensionRegistry({
    elements: [{ id: "test:card", version: 1, schema }],
    hooks: [
      { id: "first", deriveOperations: () => [operation] },
      { id: "next", deriveOperations: () => [] },
    ],
  });
  const editor = new Editor(deck(), { extensions });
  expect(editor.transact({ operations: moveBy(editor.deck, ["custom"], 1, 1) }).ok).toBe(true);
  if (operation.type !== "setCustomData") throw new Error("操作の種類が異なります");
  expect(Object.isFrozen(operation.data)).toBe(false);
});

it("別資料の同名IDへ独自参照を誤って接続しない", () => {
  const source = deck();
  source.slides[0]!.elements.push({ ...element(), id: "target" });
  (source.slides[0]!.elements[0] as CustomElement).references.elements.target = "target";
  const destination = deck();
  destination.slides[0]!.elements = [{ ...element(), id: "target", data: { value: 999 } }];
  expect(() => pasteElements(destination, "s", source, ["custom"])).toThrow(/referenced/);
});
it("CommandのJSON Schemaは登録ごとに一度だけ作り、書き換えられない値で返す", () => {
  const a = new ExtensionRegistry({ commands: [{ name: "test.noop", description: "何もしない", schema, execute: () => [] }] });
  const first = a.commands()[0]!.inputSchema;
  expect(first).toMatchObject({ type: "object", properties: { value: { type: "number" } } });
  expect(a.commands()[0]!.inputSchema).toBe(first);
  expect(Object.isFrozen(first)).toBe(true);
});

it("catches exceptions and rejects editor reentry from custom element and group validators", () => {
  let shouldThrow = false;
  let editorRef: Editor | undefined;
  let shouldReenter = false;
  const extensions = new ExtensionRegistry({
    elements: [
      {
        id: "test:card",
        version: 1,
        schema,
        validate() {
          if (shouldThrow) throw new Error("boom");
          if (shouldReenter && editorRef) {
            try {
              editorRef.transact({ operations: [edit(99)] });
            } catch {
              // Swallow to verify the editor still rejects the reentrant validation.
            }
          }
          return [];
        },
      },
    ],
    groups: [
      {
        id: "test:group",
        version: 1,
        validate() {
          if (shouldThrow) throw new Error("group boom");
          return [];
        },
      },
    ],
  });

  const editor = new Editor(deck(), { extensions });
  editorRef = editor;
  const before = editor.deck;

  shouldThrow = true;
  const txThrown = editor.transact({ operations: [edit(2)] });
  expect(txThrown).toMatchObject({ ok: false, errors: [{ code: "extension-check" }] });
  if (!txThrown.ok) expect(txThrown.errors[0]?.code).toBe("extension-check");
  const propThrown = editor.propose({ baseVersion: editor.version, operations: [edit(2)] });
  expect(propThrown.operations).toBeNull();
  expect(propThrown.preview).toBeNull();
  expect(propThrown.errors[0]?.code).toBe("extension-check");
  expect(editor.deck).toBe(before);

  shouldThrow = false;
  shouldReenter = true;
  const txReentry = editor.transact({ operations: [edit(3)] });
  expect(txReentry).toMatchObject({ ok: false, errors: [{ code: "hook-reentry" }] });
  if (!txReentry.ok) expect(txReentry.errors[0]?.code).toBe("hook-reentry");
  expect(editor.deck).toBe(before);

  shouldReenter = false;
  const boundDeck = deck();
  boundDeck.slides[0]!.elements = [
    {
      ...createGroup("g", [element()]),
      binding: { extension: "test:group", dataVersion: 1, data: { ok: true }, elements: { item: "custom" } },
    },
  ];
  const groupEditor = new Editor(boundDeck, { extensions });
  shouldThrow = true;
  const groupTx = groupEditor.transact({ operations: moveBy(groupEditor.deck, ["g"], 10, 10) });
  expect(groupTx).toMatchObject({ ok: false, errors: [{ code: "extension-check" }] });
  if (!groupTx.ok) expect(groupTx.errors[0]?.code).toBe("extension-check");
});

describe("group bindings on existing groups", () => {
  const registered = () => new ExtensionRegistry({ groups: [{ id: "test:a", version: 1, validate: () => [] }] });
  const binding = (extension: string) => ({ extension, dataVersion: 1, data: {}, elements: { item: `${extension}-child` } });
  const boundDeck = () => {
    const d = createDeck();
    const group = (id: string, bound?: string) => ({
      ...createGroup(id, [createShape(`${bound ?? id}-child`, "rect", createFrame(0, 0, 1000, 1000))]),
      ...(bound ? { binding: binding(bound) } : {}),
    });
    d.slides.push(createSlide("s", [group("plain"), group("unknown", "test:unknown")]));
    return d;
  };
  const setBinding = (elementId: string, value: unknown): Operation => ({
    type: "setElementProps",
    elementId,
    props: { binding: value as never },
  });

  it("rejects attaching or removing the binding of an unregistered extension, and keeps earlier undo steps", () => {
    const editor = new Editor(boundDeck(), { extensions: registered() });
    const initial = editor.deck;
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "plain", props: { name: "Changed" } }] }).ok).toBe(true);
    const plainChild = { ...binding("test:unknown"), elements: { item: "plain-child" } };
    expect(editor.transact({ operations: [setBinding("plain", plainChild)] })).toMatchObject({
      ok: false,
      errors: [{ code: "extension-readonly" }],
    });
    expect(editor.transact({ operations: [setBinding("unknown", null)] })).toMatchObject({
      ok: false,
      errors: [{ code: "extension-readonly" }],
    });
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(initial);
  });

  it("attaches and removes a registered binding, and inserts and deletes whole groups with any binding", () => {
    const editor = new Editor(boundDeck(), { extensions: registered() });
    const plainChild = { ...binding("test:a"), elements: { item: "plain-child" } };
    expect(editor.transact({ operations: [setBinding("plain", plainChild)] }).ok).toBe(true);
    expect(editor.transact({ operations: [setBinding("plain", null)] }).ok).toBe(true);
    const unknown = editor.deck.slides[0]!.elements[1]!;
    expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "unknown" }] }).ok).toBe(true);
    expect(editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: unknown }] }).ok).toBe(
      true,
    );
  });
});

describe("extensions whose callbacks fail", () => {
  it("leaves out a summary that throws or cannot be copied, instead of failing the caller", () => {
    const cyclic: Record<string, unknown> = {};
    cyclic.self = cyclic;
    const summarizing = (summarize: () => unknown) =>
      new ExtensionRegistry({ elements: [{ id: "test:card", version: 1, schema, summarize: summarize as never }] });
    const throwing = summarizing(() => {
      throw new Error("summary crash");
    });
    expect(throwing.summarize(element())).toBeUndefined();
    expect(summarizing(() => cyclic).summarize(element())).toBeUndefined();
    expect(summarizing(() => ({ total: 1 })).summarize(element())).toEqual({ total: 1 });
  });

  it("names the element of a migration that throws or returns data that contains itself", () => {
    const cyclic: Record<string, unknown> = {};
    cyclic.self = cyclic;
    const migrating = (migrate: () => unknown) =>
      new ExtensionRegistry({ elements: [{ id: "test:card", version: 2, schema, migrate: migrate as never }] });
    const open = (registry: ExtensionRegistry) => () => registry.prepare(deck());
    expect(
      open(
        migrating(() => {
          throw new Error("migrate crash");
        }),
      ),
    ).toThrow(
      expect.objectContaining({ code: "extension-migration", message: expect.stringMatching(/custom \(test:card\): migrate crash/u) }),
    );
    expect(
      open(
        migrating(() => {
          throw new OperationError("extension-data", "legacy data");
        }),
      ),
    ).toThrow(expect.objectContaining({ code: "extension-data", message: "Cannot migrate the data of custom (test:card): legacy data" }));
    expect(open(migrating(() => cyclic))).toThrow(expect.objectContaining({ code: "extension-migration" }));
    expect(open(migrating(() => ({ value: 2 })))().slides[0]!.elements[0]).toMatchObject({ dataVersion: 2, data: { value: 2 } });
  });

  it("reports the element fields that an extension returns wrongly, and input errors in ASCII", () => {
    const creating = (build: () => unknown, input = Type.Object({})) =>
      new ExtensionRegistry({
        elements: [{ id: "test:card", version: 1, schema, create: { description: "Card", schema: input, build: build as never } }],
      });
    const create =
      (registry: ExtensionRegistry, input: unknown = {}) =>
      () =>
        registry.createElement("test:card", "c", input, createFrame(0, 0, 10, 10));
    expect(create(creating(() => ({ data: { value: 1 }, name: 123 })))).toThrow(
      expect.objectContaining({ code: "extension-data", message: expect.stringContaining("returned an invalid element") }),
    );
    const coded = creating(() => ({ data: { value: 1 } }), Type.Object({ code: Type.String({ pattern: "^[A-Z]+$" }) }));
    expect(create(coded, { code: "abc" })).toThrow(
      expect.objectContaining({ code: "extension-input", message: expect.stringContaining("string (^[A-Z]+$)") }),
    );
  });
});

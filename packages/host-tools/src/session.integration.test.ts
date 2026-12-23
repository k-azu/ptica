import { coreValidation } from "@ptica/core/validation";
import { createKpi, kpiExtension } from "@ptica/example-kpi";
import { createTextCard, textCardExtension } from "@ptica/example-text-card";
import { CHART_ID, chartFromTsv } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import {
  addStandardMaster,
  addTextBox,
  applyMasterLayout,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  fitTableRows,
  pageNumberElement,
  setDefaultMasterLayout,
  setPageNumbering,
  setPlainText,
} from "@ptica/extension-office/model";
import { createSlideSdk } from "@ptica/sdk";
import { describe, expect, it, vi } from "vitest";
import { importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { DocumentSession } from "./session.ts";
import { toolErrorBody } from "./tool-error.ts";

const sdk = createSlideSdk(officeExtension, kpiExtension, textCardExtension);

function sample() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  return deck;
}
it("ホストへの確定・外部編集・Undo相当の復元で版を巻き戻さない", async () => {
  const initial = sample();
  let text = JSON.stringify(initial);
  const session = new DocumentSession(sdk, initial, async (deck) => {
    text = JSON.stringify(deck);
    session.ingest(JSON.parse(text));
    return true;
  });
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  expect(session.editor.version).toBe(1);
  expect(JSON.parse(text)).toEqual(session.editor.deck);
  const changed = session.editor.deck;
  session.ingest(initial);
  expect(session.editor.version).toBe(2);
  session.ingest(changed);
  expect(session.editor.version).toBe(3);
  await expect(session.apply([], 1)).rejects.toThrow("changed");
});

it("passes the mergeKey of an applied edit to the host's write", async () => {
  // The host keeps the undo history, and merges the steps of consecutive edits with the same key, such as typing.
  const writes: { mergeKey?: string }[] = [];
  const session = new DocumentSession(sdk, sample(), async (_deck, change) => {
    writes.push(change);
    return true;
  });
  await session.apply(addTextBox(session.editor.deck, "s", "t", createFrame(0, 0, 1000000, 1000000), "a"), 0, { mergeKey: "typing:t" });
  await session.apply(setPlainText(session.editor.deck, { elementId: "t" }, "ab"), 1, { mergeKey: "typing:t" });
  await session.apply(setPlainText(session.editor.deck, { elementId: "t" }, "abc"), 2);
  expect(writes).toEqual([{ mergeKey: "typing:t" }, { mergeKey: "typing:t" }, {}]);
});

it("takes a document in the drawing form, as a host that opens files in that form passes it", async () => {
  const view = sample();
  view.slides[0]!.elements.push(createShape("star", "star5", createFrame(0, 0, 914400, 914400)));
  const session = new DocumentSession(sdk, view, async () => true);
  expect(session.editor.deck).toEqual(sdk.storeDocument(view));
  const moved = structuredClone(view);
  moved.slides[0]!.elements[0]!.frame = createFrame(12700, 0, 914400, 914400);
  expect(session.ingest(moved)).not.toHaveLength(0);
  expect(session.editor.deck).toEqual(sdk.storeDocument(moved));
});
it("位置のUndoは属性の差分だけを返し、本文と他ページの参照を保持する", async () => {
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const frame = before.slides[0]!.elements[0]!.frame;
  await session.apply([{ type: "setElementProps", elementId: "t", props: { frame: { ...frame, x: 10000 } } }], 1);
  const changed = session.editor.deck;
  const patch = session.ingest(structuredClone(before));
  expect(patch).toEqual([{ type: "setElementProps", elementId: "t", props: { frame }, preserveLayout: true }]);
  expect(session.editor.deck).toEqual(before);
  const a = session.editor.deck.slides[0]!.elements[0]!,
    b = changed.slides[0]!.elements[0]!;
  expect(a.type === "shape" && b.type === "shape" && a.text === b.text).toBe(true);
  session.ingest(structuredClone(changed));
  expect(session.editor.deck).toEqual(changed);
});
it("外部更新では変更したページだけを置換し、未変更ページを保持する", () => {
  const deck = sample();
  for (let i = 0; i < 39; i++) deck.slides.push(createSlide(`s${i}`));
  const session = new DocumentSession(sdk, deck, async () => true);
  const stable = session.editor.deck.slides[2];
  const events: import("@ptica/extension-office/model").ChangeEvent[] = [];
  session.editor.subscribe((event) => events.push(event));
  const next = structuredClone(deck);
  next.slides[0]!.notes = "変更";
  session.ingest(next);
  expect(events[0]!.operations).toHaveLength(2);
  expect(session.editor.deck.slides[2]).toBe(stable);
  expect(session.editor.deck).toEqual(next);
  next.slides.reverse();
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
  next.slides.splice(2, 4);
  next.slides.splice(1, 0, createSlide("new"));
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
  session.ingest(deck);
  expect(session.editor.deck).toEqual(deck);
});

it("keeps an empty section in its place when an undo brings back a slide of another structure", async () => {
  const deck = sample();
  const [first] = deck.slides;
  deck.sections = [
    { id: "empty", name: "Empty", slideIds: [] },
    { id: "full", name: "Full", slideIds: [first!.id] },
  ];
  const session = new DocumentSession(sdk, deck, async () => true);
  await session.apply(addTextBox(deck, first!.id, "t", createFrame(0, 0, 1000000, 1000000), "text"), 0);
  session.ingest(deck);
  expect(session.editor.deck).toEqual(deck);
});

it("ページ番号の設定・番号枠の解除・外部Undoを差分同期する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  const original = session.editor.deck;
  await session.apply(setPageNumbering(original, { enabled: true, start: 0, hideFirst: true }), 0);
  const numbered = session.editor.deck;
  await session.apply([{ type: "setElementProps", elementId: pageNumberElement(numbered.slides[0]!)!.id, props: { pageNumber: null } }], 1);
  const staticDeck = session.editor.deck;
  session.ingest(numbered);
  expect(session.editor.deck).toEqual(numbered);
  session.ingest(staticDeck);
  expect(session.editor.deck).toEqual(staticDeck);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
  session.ingest(numbered);
  expect(session.editor.deck).toEqual(numbered);
});

it("番号の有効・無効の外部Undoは文書設定の差分だけを同期する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  await session.apply(setPageNumbering(session.editor.deck, { enabled: true }), 0);
  const enabled = session.editor.deck;
  await session.apply(setPageNumbering(enabled, { enabled: false }), 1);
  const patch = session.ingest(enabled);
  expect(patch).toEqual([{ type: "setDeckProps", props: { pageNumbering: { enabled: true, start: 1 } } }]);
  expect(session.editor.deck.slides[0]).toBe(enabled.slides[0]);
});

it("既定レイアウトの外部Undo/Redoを差分と文書置換の両方で同期する", async () => {
  const session = new DocumentSession(sdk, sample(), async () => true);
  await session.apply(addStandardMaster(session.editor.deck, "standard"), session.editor.version);
  const before = session.editor.deck,
    id = before.masterLayouts![1]!.id;
  await session.apply(setDefaultMasterLayout(before, id), session.editor.version);
  const after = session.editor.deck;
  expect(session.ingest(before)).toEqual([{ type: "setDeckProps", props: { defaultMasterLayoutId: before.defaultMasterLayoutId } }]);
  expect(session.editor.deck).toEqual(before);
  session.ingest(after);
  expect(session.editor.deck).toEqual(after);
  const resized = { ...before, slideSize: { ...before.slideSize, cx: before.slideSize.cx + 100 } };
  delete resized.defaultMasterLayoutId;
  session.ingest(resized);
  expect(session.editor.deck.defaultMasterLayoutId).toBeUndefined();
  session.ingest(after);
  expect(session.editor.deck).toEqual(after);
});

it("独自データの外部更新とUndo相当の復元は専用Operationを通す", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(
    createKpi("kpi", createFrame(0, 0, 1000000, 1000000), { title: "売上", value: 1, unit: "円", color: "FFFFFF" }),
  );
  const session = new DocumentSession(sdk, initial, async () => true);
  const next = structuredClone(initial);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("KPIがありません");
  card.data = { ...(card.data as object), value: 2 };
  expect(session.ingest(next)).toEqual([{ type: "setCustomData", elementId: "kpi", dataVersion: 1, data: card.data }]);
  expect(session.editor.deck).toEqual(next);
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it.each([false, true])("禁則設定の外部変更と保存を反映する（文書全体の置換: %s）", async (replace) => {
  const initial = sample();
  const write = vi.fn(async (_deck: import("@ptica/extension-office/model").Deck) => true);
  const session = new DocumentSession(sdk, initial, write);
  for (const value of [true, false, undefined]) {
    const external = structuredClone(session.editor.deck);
    if (value === undefined) delete external.strictFirstAndLastChars;
    else external.strictFirstAndLastChars = value;
    if (replace) external.slideSize.cx += 100;
    expect(session.ingest(external).length).toBeGreaterThan(0);
    expect(session.editor.deck).toEqual(external);
    await session.apply([{ type: "setSlideProps", slideId: "s", props: { notes: String(value) } }], session.editor.version);
    const saved = write.mock.lastCall![0];
    expect(saved.strictFirstAndLastChars).toBe(value);
    if (value === undefined) expect(saved).not.toHaveProperty("strictFirstAndLastChars");
  }
});

it("restores a named text slot from the host's history with text operations, which conflict with an earlier edit of the card", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(sdk, initial, async () => true);
  const original = session.editor.deck;
  const proposal = session.editor.propose({
    baseVersion: 0,
    operations: setPlainText(original, { elementId: "card", textSlot: "title" }, "AIの見出し"),
  });
  const next = structuredClone(original);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("カードがありません");
  const body = card.textSlots!.body!;
  body.paragraphs[0]!.align = "center";
  body.paragraphs[0]!.latinLineBreak = true;
  body.paragraphs[0]!.endStyle.bold = true;
  body.paragraphSpacingAtEdges = true;
  body.anchor = "bottom";
  body.paragraphs[0]!.inlines = [{ ...body.paragraphs[0]!.inlines[0]!, type: "text", text: "人間の本文" }];
  const operations = session.ingest(next);
  expect(operations.every((op) => "textSlot" in op && op.textSlot === "body")).toBe(true);
  expect(session.editor.deck).toEqual(next);
  expect(session.editor.propose(proposal.input).conflicts.map((c) => c.target)).toEqual(["element:card"]);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
  session.ingest(next);
  expect(session.editor.deck).toEqual(next);
});

it("表示を開かず拡張の棒グラフの値を確定し、ネイティブPPTXを出力できる", async () => {
  const deck = sample();
  const session = new DocumentSession(sdk, deck, async () => true);
  const data = (value: number) => chartFromTsv(`項目\t件数\n前期\t${value}`, "bar", "集計");
  const element = session.editor.extensions.createElement(CHART_ID, "b", data(2), createFrame(0, 0, 3000000, 2000000));
  await session.apply([{ type: "insertElement", slideId: "s", parentId: null, index: 0, element }], 0);
  expect(session.editor.extensions.definition("ptica:bar-chart")).toBeUndefined();
  await session.apply(
    [
      {
        type: "setCustomData",
        elementId: "b",
        dataVersion: 1,
        data: data(-4.5),
      },
    ],
    1,
  );
  const result = await sdk.exportPptx(sdk.storeDocument(session.editor.deck));
  expect(importPptx(result.data).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    data: { series: [{ values: [-4.5] }] },
  });
});

it("takes in a restored version that it wrote without checking the whole document again", async () => {
  // VS Code's undo restores a version that shares its unchanged parts with the Editor. With large chart data, checking
  // the whole document four times and writing both versions out as text to compare them took about 0.4 s for each undo.
  // The Editor commits the documents that the session writes, so a version that the session wrote is known as checked.
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const frame = before.slides[0]!.elements[0]!.frame;
  await session.apply([{ type: "setElementProps", elementId: "t", props: { frame: { ...frame, x: 10000 } } }], 1);
  const checks = [vi.spyOn(coreValidation.checks, "deck"), vi.spyOn(Editor.validation.checks, "deck")];
  const stringify = vi.spyOn(JSON, "stringify");
  try {
    expect(session.ingest(before)).toEqual([{ type: "setElementProps", elementId: "t", props: { frame }, preserveLayout: true }]);
    expect(checks.map((check) => check.mock.calls.length)).toEqual([0, 0]);
    const documents = stringify.mock.calls.filter(
      ([value]) => !!value && typeof value === "object" && ("slides" in value || "elements" in value),
    );
    expect(documents).toEqual([]);
  } finally {
    vi.restoreAllMocks();
  }
  expect(session.editor.deck).toEqual(before);
});

it("rejects an edit whose drawing view is invalid", async () => {
  // The Editor checks the drawing view of the changed slides, in place of a check of the whole document.
  const initial = sample();
  const session = new DocumentSession(sdk, initial, async () => true);
  await session.apply(addTextBox(initial, "s", "t", createFrame(0, 0, 1000000, 1000000), "本文"), 0);
  const before = session.editor.deck;
  const next = structuredClone(before);
  Object.assign(next.slides[0]!.elements[0]!, {
    geometryExtension: { extension: "ptica.office.geometry", dataVersion: 1, data: { unknown: true } },
  });
  expect(() => session.ingest(next)).toThrow("Invalid Office shape data.");
  expect(session.editor.deck).toBe(before);
});

const withKpi = () => {
  const deck = sample();
  deck.slides[0]!.elements.push(
    createKpi("kpi", createFrame(0, 0, 1000000, 1000000), { title: "売上", value: 1, unit: "円", color: "FFFFFF" }),
  );
  return deck;
};

it.each([false, true])("takes in metadata changed outside the Editor (whole document replaced: %s)", (replace) => {
  // A VS Code undo or an edit of the JSON text can change the metadata of the document and of its elements.
  const initial = withKpi();
  const session = new DocumentSession(sdk, initial, async () => true);
  const changed = structuredClone(initial);
  changed.metadata = { "com.example.app": { revision: 1 } };
  changed.slides[0]!.metadata = { "com.example.app": { page: 1 } };
  changed.slides[0]!.elements[0]!.metadata = { "com.example.app": { recordId: "record-1" } };
  if (replace) changed.slideSize.cx += 100;
  const operations = session.ingest(changed);
  expect(session.editor.deck).toEqual(changed);
  // Without other changes, metadata is set on its own and the slide is kept, so it does not conflict with other edits.
  if (!replace)
    expect(operations.map((op) => (op.type === "setMetadata" ? op.target.kind : op.type))).toEqual(["deck", "slide", "element"]);
  const edited = structuredClone(changed);
  edited.metadata = { "com.example.app": { revision: 2 } };
  edited.slides[0]!.metadata = { "com.example.app": { page: 2 } };
  edited.slides[0]!.elements[0]!.metadata = { "com.example.app": { recordId: "record-2" } };
  session.ingest(edited);
  expect(session.editor.deck).toEqual(edited);
  // Restoring the first version removes the metadata again.
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it("takes in a frame constraint of a custom element changed outside the Editor", () => {
  // setElementProps cannot set the frame constraint, so the slide is replaced.
  const initial = withKpi();
  const session = new DocumentSession(sdk, initial, async () => true);
  const changed = structuredClone(initial);
  Object.assign(changed.slides[0]!.elements[0]!, { frameConstraint: "axisAligned" });
  expect(session.ingest(changed).map((op) => op.type)).toEqual(["deleteSlide", "insertSlide"]);
  expect(session.editor.deck).toEqual(changed);
  session.ingest(initial);
  expect(session.editor.deck).toEqual(initial);
});

it("takes in vertical text removed from a text slot outside the Editor", () => {
  // setTextBodyProps keeps a property that is left out, so a removed one is sent as null.
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(sdk, initial, async () => true);
  const original = session.editor.deck;
  const vertical = structuredClone(original);
  const card = vertical.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("The card is missing.");
  card.textSlots!.body!.vertical = "eaVert";
  session.ingest(vertical);
  expect(session.editor.deck).toEqual(vertical);
  session.ingest(original);
  expect(session.editor.deck).toEqual(original);
});

it("ingests one property of a text slot changed outside the Editor, which conflicts with an earlier edit of the card", () => {
  const initial = sample();
  initial.slides[0]!.elements.push(createTextCard("card", createFrame(0, 0, 1000000, 1000000)));
  const session = new DocumentSession(sdk, initial, async () => true);
  const original = session.editor.deck;
  const proposal = session.editor.propose({
    baseVersion: session.editor.version,
    operations: [{ type: "setTextBodyProps", elementId: "card", textSlot: "body", props: { vertical: "eaVert" } }],
  });
  expect(proposal.conflicts).toEqual([]);
  const next = structuredClone(original);
  const card = next.slides[0]!.elements[0]!;
  if (card.type !== "custom") throw new Error("The card is missing.");
  card.textSlots!.body!.anchor = "bottom";
  expect(session.ingest(next)).toEqual([{ type: "setTextBodyProps", elementId: "card", textSlot: "body", props: { anchor: "bottom" } }]);
  expect(session.editor.deck).toEqual(next);
  expect(session.editor.propose(proposal.input).conflicts.map((c) => c.target)).toEqual(["element:card"]);
});

/** A promise with its resolve function, like Promise.withResolvers, which the ES2023 library does not declare. */
function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((r) => {
    resolve = r;
  });
  return { promise, resolve };
}

describe("an agent's writes through the host", () => {
  function notesDeck() {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("A"), createSlide("B"));
    return deck;
  }
  const setNotes = (slideId: string, notes: string) => ({ type: "setSlideProps" as const, slideId, props: { notes } });
  const write = (session: DocumentSession, edits: unknown[], extra: object = {}, view = {}) =>
    session.run("edit_deck", { baseVersion: session.editor.version, title: "Notes", edits, ...extra }, view);
  const notes = ({ editor }: DocumentSession) => editor.deck.slides.map((slide) => slide.notes);
  const id = (outcome: Awaited<ReturnType<typeof write>>) => {
    if (!outcome.ok) throw outcome.error;
    return (outcome.value as { changeId: string }).changeId;
  };

  it("writes the document that the Editor then commits, with what the view measured, and records the change", async () => {
    const stored: unknown[] = [];
    const session = new DocumentSession(sdk, sample(), async (deck) => stored.push(deck) > 0);
    const table = { type: "addTable", slideId: "s", id: "t", rect: { x: 0, y: 0, width: 236, height: 15 }, rows: 1, columns: 1 };
    const measure = vi.fn(async (proposal: import("@ptica/extension-office/model").Proposal) => {
      const element = proposal.preview!.slides[0]!.elements[0]!;
      if (element.type !== "table") throw new Error("Table not found.");
      return fitTableRows(proposal.preview!, "t", Object.fromEntries(element.cells.map((cell) => [cell.id, 1000000])));
    });
    const changeId = id(await write(session, [table], {}, { measure }));
    expect(session.editor.deck.slides[0]!.elements[0]!.frame.cy).toBeGreaterThan(200000);
    expect(stored).toEqual([session.editor.deck]);
    expect(session.changes.list()).toMatchObject([{ id: changeId, parts: [{ key: "slide:s", applied: true }] }]);
  });

  it("changes neither document when the host cannot write, and takes the write again", async () => {
    const session = new DocumentSession(sdk, notesDeck(), vi.fn().mockResolvedValueOnce(false).mockResolvedValue(true));
    await expect(write(session, [setNotes("A", "agent")])).rejects.toMatchObject({ body: { code: "write-failed" } });
    expect(session.editor.version).toBe(0);
    expect(session.changes.list()).toEqual([]);
    expect((await write(session, [setNotes("A", "agent")])).ok).toBe(true);
    expect(notes(session)).toEqual(["agent", ""]);
  });

  it("runs writes one at a time, so that an agent's write and the person's edit both land", async () => {
    const finish = [deferred<boolean>(), deferred<boolean>()];
    const written: string[] = [];
    const session = new DocumentSession(sdk, notesDeck(), (deck) => {
      written.push(deck.slides.map((slide) => slide.notes).join());
      return finish[written.length - 1]!.promise;
    });
    const agent = write(session, [setNotes("A", "agent")]);
    await vi.waitFor(() => expect(written).toEqual(["agent,"]));
    // The person's edit waits for the write, and then goes again on the version that the write made.
    const person = session.apply([setNotes("B", "person")], 0);
    finish[0]!.resolve(true);
    expect((await agent).ok).toBe(true);
    await expect(person).rejects.toMatchObject({ body: { code: "stale-write" } });
    finish[1]!.resolve(true);
    await session.apply([setNotes("B", "person")], 1);
    expect(written).toEqual(["agent,", "agent,person"]);
    expect(notes(session)).toEqual(["agent", "person"]);
  });

  it("writes again on a change from outside that came before the host wrote", async () => {
    const external = notesDeck();
    external.slides[1]!.notes = "human";
    const isCurrent: boolean[] = [];
    const session: DocumentSession = new DocumentSession(sdk, notesDeck(), async (_deck, _change, current) => {
      if (!isCurrent.length) session.ingest(external);
      isCurrent.push(current());
      return current();
    });
    expect((await write(session, [setNotes("A", "agent")])).ok).toBe(true);
    expect(isCurrent).toEqual([false, true]);
    expect(notes(session)).toEqual(["agent", "human"]);
  });

  it("requires the host's document after a write that the Editor could not follow", async () => {
    const external = notesDeck();
    external.slides[1]!.notes = "human";
    const store = vi.fn(async () => {
      session.ingest(external);
      return true;
    });
    const session: DocumentSession = new DocumentSession(sdk, notesDeck(), store);
    const failure = { body: { code: "resync-required" } };
    await expect(write(session, [setNotes("A", "agent")])).rejects.toMatchObject(failure);
    await expect(write(session, [setNotes("A", "agent")])).rejects.toMatchObject(failure);
    await expect(session.apply([], 1)).rejects.toMatchObject(failure);
    expect(store).toHaveBeenCalledTimes(1);
    store.mockResolvedValue(true);
    session.ingest(external);
    expect((await write(session, [setNotes("A", "agent")])).ok).toBe(true);
    expect(notes(session)).toEqual(["agent", "human"]);
  });

  it("takes the write in from the host's document when its own commit fails, and records it once", async () => {
    let stored = notesDeck();
    const session: DocumentSession = new DocumentSession(
      sdk,
      stored,
      async (deck) => {
        stored = deck as typeof stored;
        return true;
      },
      { reload: () => void session.ingest(structuredClone(stored)) },
    );
    vi.spyOn(session.editor, "accept").mockImplementationOnce(() => {
      throw new Error("Commit failed");
    });
    const changeId = id(await write(session, [setNotes("A", "agent")]));
    expect(notes(session)).toEqual(["agent", ""]);
    expect(await session.revert(changeId)).toBe(true);
    expect(notes(session)).toEqual(["", ""]);
    expect(stored).toEqual(session.editor.deck);
  });

  it("writes nothing for an edit that leaves the document as it was", async () => {
    const write = vi.fn(async () => true);
    const session = new DocumentSession(sdk, notesDeck(), write);
    await session.apply([setNotes("A", "typed"), setNotes("A", "")], 0);
    expect([write.mock.calls.length, session.editor.version]).toEqual([0, 0]);
  });

  it("tells the person's host with a code that it does not know a change", async () => {
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const error = await session.revert("missing").catch((error: unknown) => error);
    expect(toolErrorBody(error)).toEqual({
      code: "change-unknown",
      error: "This document has no change missing. read_deck lists the recent changes with their IDs.",
    });
  });

  it("records one change for one write when the agent sends the same call twice", async () => {
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const idle = deferred<void>();
    const view = { settle: () => idle.promise };
    // Both calls wait for the person, so the second is ready when the first commits the same document.
    const calls = ["First", "Again"].map((title) => write(session, [setNotes("A", "agent")], { title }, view));
    idle.resolve();
    const [first, again] = await Promise.all(calls);
    expect(again).toMatchObject({ ok: false, error: { body: { code: "edit-conflict" } } });
    expect(session.changes.list()).toMatchObject([{ id: id(first!), title: "First" }]);
  });

  it("does not list an edit of the person as a write that waited for the same content", async () => {
    const stored = [deferred<boolean>()];
    const session = new DocumentSession(sdk, notesDeck(), () => stored.shift()?.promise ?? Promise.resolve(true));
    const [finish] = stored as [ReturnType<typeof deferred<boolean>>];
    const remove = { type: "deleteSlide" as const, slideId: "B" };
    const person = session.apply([remove], 0);
    const agent = write(session, [remove]);
    finish.resolve(true);
    await person;
    expect((await agent).ok).toBe(false);
    expect(session.changes.list()).toEqual([]);
  });

  it("does not list an edit of the person as a write that failed before", async () => {
    const session = new DocumentSession(sdk, notesDeck(), vi.fn().mockResolvedValueOnce(false).mockResolvedValue(true));
    await expect(write(session, [setNotes("A", "same")])).rejects.toMatchObject({ body: { code: "write-failed" } });
    await session.apply([setNotes("A", "same")], 0);
    expect(session.changes.list()).toEqual([]);
  });

  it("does not take an edit of the person for a take-back that failed before", async () => {
    const session = new DocumentSession(sdk, notesDeck(), async () => true);
    const changeId = id(await write(session, [setNotes("A", "agent")]));
    const busy = { settle: () => Promise.reject(new Error("busy")) };
    await expect(session.run("revert_change", { changeId }, busy)).rejects.toThrow("busy");
    // The person empties the notes by hand and writes on from the words of the agent.
    await session.apply([setNotes("A", "")], 1);
    await session.apply([setNotes("A", "agent and person")], 2);
    expect(session.changes.list()).toMatchObject([{ parts: [{ applied: true, editedSince: true }] }]);
  });

  it("takes a change back through the host for the person, and says when none of it is left", async () => {
    const stored: unknown[] = [];
    const session = new DocumentSession(sdk, notesDeck(), async (deck) => stored.push(deck) > 0);
    const changeId = id(await write(session, [setNotes("A", "agent"), setNotes("B", "agent")]));
    expect(await session.revert(changeId, ["slide:B"])).toBe(true);
    expect(notes(session)).toEqual(["agent", ""]);
    expect(stored.at(-1)).toEqual(session.editor.deck);
    expect(await session.revert(changeId)).toBe(true);
    expect(await session.revert(changeId)).toBe(false);
    expect(stored).toHaveLength(3);
    await expect(session.revert("missing")).rejects.toMatchObject({ body: { code: "change-unknown" } });
  });

  it("says that a change cannot be taken back, and writes nothing", async () => {
    const stored: unknown[] = [];
    const session = new DocumentSession(sdk, notesDeck(), async (deck) => stored.push(deck) > 0);
    const changeId = id(await write(session, [{ type: "addStandardMaster", id: "m" }]));
    await session.apply(applyMasterLayout(session.editor.deck, "A", "m.layout1"), session.editor.version);
    await expect(session.revert(changeId)).rejects.toMatchObject({ body: { code: "invalid-document" } });
    expect(stored).toHaveLength(2);
    expect(session.changes.list()).toMatchObject([{ id: changeId, parts: [{ applied: true }] }]);
  });

  it("updates change standing when revert lands through reload after accept fails", async () => {
    let saved = notesDeck();
    let failAcceptOnce = false;
    const session = new DocumentSession(
      sdk,
      saved,
      async (deck) => {
        saved = deck;
        return true;
      },
      {
        reload: () => {
          session.ingest(saved);
        },
      },
    );
    const changeId = id(await write(session, [setNotes("A", "agent")]));
    const accept = session.editor.accept.bind(session.editor);
    vi.spyOn(session.editor, "accept").mockImplementation((proposal) => {
      if (failAcceptOnce) {
        failAcceptOnce = false;
        throw new Error("simulated accept failure");
      }
      return accept(proposal);
    });
    failAcceptOnce = true;
    expect(await session.revert(changeId)).toBe(true);
    expect(session.changes.list()).toMatchObject([{ id: changeId, parts: [{ applied: false }] }]);
    // A later edit on the same slide must not resurrect the taken-back change.
    await session.apply([setNotes("A", "person later")], session.editor.version);
    expect(session.changes.list()).toMatchObject([{ id: changeId, parts: [{ applied: false, editedSince: false }] }]);
  });

  it("stops retrying revert with editor-busy when the document keeps changing", async () => {
    let racing = false;
    let tick = 0;
    const raceSession = new DocumentSession(sdk, notesDeck(), async () => {
      if (!racing) return true;
      raceSession.ingest({
        ...raceSession.editor.deck,
        slides: raceSession.editor.deck.slides.map((s) => (s.id === "B" ? { ...s, notes: `tick-${++tick}` } : s)),
      });
      return false;
    });
    const racedId = id(await write(raceSession, [setNotes("A", "agent")]));
    racing = true;
    await expect(raceSession.revert(racedId)).rejects.toMatchObject({ body: { code: "editor-busy" } });
  });
});

describe("errors of a user's edit", () => {
  const notes = (text: string) => [{ type: "setSlideProps" as const, slideId: "s", props: { notes: text } }];

  it("reports a changed document, a failed write and an invalid edit by code", async () => {
    const stale = new DocumentSession(sdk, sample(), async () => true);
    await stale.apply(notes("first"), 0);
    // The same code as a document that changes while the host writes, so that a host handles both the same way.
    await expect(stale.apply(notes("late"), 0)).rejects.toMatchObject({ body: { code: "stale-write", version: 1 } });

    const unwritten = new DocumentSession(sdk, sample(), async () => false);
    await expect(unwritten.apply(notes("lost"), 0)).rejects.toMatchObject({ body: { code: "write-failed" } });
    expect(unwritten.editor.version).toBe(0);

    const invalid = new DocumentSession(sdk, sample(), async () => true);
    await expect(invalid.apply([{ type: "deleteSlide", slideId: "missing" }], 0)).rejects.toMatchObject({
      body: { code: "invalid-document" },
    });
    expect(invalid.editor.version).toBe(0);
  });

  it("returns the committed version and operations from apply, even on no-ops", async () => {
    const session = new DocumentSession(sdk, sample(), async () => true);
    const noop = await session.apply([{ type: "setSlideProps", slideId: "s", props: { notes: "" } }], 0);
    expect(noop).toEqual({ version: 0, operations: [] });
    const committed = await session.apply(notes("hello"), 0);
    expect(committed.version).toBe(1);
    expect(committed.operations).toEqual(notes("hello"));
  });
});

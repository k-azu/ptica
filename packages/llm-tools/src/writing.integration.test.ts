// An agent's writes: they go into the document at once, merge with what the person changed meanwhile, and stay in the
// change log, from which the person and the agent take them back.
import { applyOperation } from "@ptica/core/app-api";
import {
  applyMasterLayout,
  createDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  type Operation,
} from "@ptica/extension-office/model";
import { describe, expect, it, vi } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { type ChangeLogEvent, createDeckTools, type DeckToolsHost } from "./index.ts";

const plainTextBody = (text: string) => createTextBody([createParagraph([createTextRun(text)])]);
/** Slides s1, s2 and s3, each with a text box of the same number. */
function setup() {
  const deck = createDeck();
  deck.slides = [1, 2, 3].map((n) =>
    createSlide(`s${n}`, [createTextBox(`t${n}`, createFrame(0, 0, 3000000, 600000), plainTextBody(`text ${n}`))]),
  );
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  tools.execute("read_deck", {});
  return { editor, tools };
}
const write = (elementId: string, text: string) => ({ type: "setPlainText", elementId, text });
const typed = (elementId: string, text: string): Operation => ({
  type: "setElementProps",
  elementId,
  props: { text: plainTextBody(text) },
});
const texts = (deck: Deck) =>
  deck.slides.map(({ elements: [element] }) =>
    element?.type === "shape"
      ? element.text!.paragraphs.flatMap((p) => p.inlines.map((i) => (i.type === "text" ? i.text : ""))).join("")
      : undefined,
  );
type Tools = ReturnType<typeof createDeckTools>;
const edit = (tools: Tools, baseVersion: number, edits: unknown[], extra: object = {}) =>
  tools.execute("edit_deck", { baseVersion, title: "Rewrite", edits, ...extra });

it("applies an edit written for an earlier version on top of what the person changed elsewhere", () => {
  const { editor, tools } = setup();
  editor.transact({ operations: [typed("t2", "person")] });
  const result = toolValue(edit(tools, 0, [write("t1", "agent")]));
  expect(result).toMatchObject({ version: 2, changes: { slides: ["s1"], elements: ["t1"] } });
  expect(texts(editor.deck)).toEqual(["agent", "person", "text 3"]);
  // The version that the write returns is a base for the next one, without another read.
  expect(edit(tools, result.version, [write("t3", "agent")]).isError).toBe(false);
});

it("applies nothing when the person changed the same content, and names what changed and what to do", () => {
  const { editor, tools } = setup();
  editor.transact({ operations: [typed("t2", "person")] });
  const refused = toolError(edit(tools, 0, [write("t1", "agent"), write("t2", "agent")]));
  expect(refused).toMatchObject({
    code: "edit-conflict",
    version: 1,
    conflicts: [{ target: "element:t2", operation: { elementId: "t2" } }],
  });
  expect(refused.error).toContain("keep what the user changed, and retry with baseVersion 1");
  // The agent's own later write is as good a reason, so the error does not blame the user.
  expect(refused.error).toContain("by the user or by an earlier edit of yours");
  expect(texts(editor.deck)).toEqual(["text 1", "person", "text 3"]);
  expect(tools.changes.list()).toEqual([]);
});

it("changes nothing and records nothing for an edit that writes what the deck already has", () => {
  const { editor, tools } = setup();
  const result = toolValue(edit(tools, 0, [write("t1", "text 1")]));
  expect(result).toMatchObject({ version: 0, note: expect.stringContaining("nothing changed") });
  expect(result).not.toHaveProperty("changeId");
  expect(editor.canUndo).toBe(false);
  expect(tools.changes.list()).toEqual([]);
});

it("asks to read again once the Editor no longer keeps what changed since the version", () => {
  const editor = new Editor(setup().editor.deck, { logLimit: 1 });
  const tools = createDeckTools(editor);
  tools.execute("read_deck", {});
  for (const text of ["a", "b"]) editor.transact({ operations: [typed("t2", text)] });
  expect(toolError(edit(tools, 0, [write("t1", "agent")])).code).toBe("base-unavailable");
});

describe("changes", () => {
  it("adds the writes of one request to one change, and lists the changes by their last write", () => {
    const { tools } = setup();
    const first = toolValue(edit(tools, 0, [write("t1", "one")], { request: "Shorten it", summary: "Shortened the title." }));
    const other = toolValue(edit(tools, first.version, [write("t3", "three")], { title: "Another" }));
    expect(tools.changes.list().map((change) => change.id)).toEqual([other.changeId, first.changeId]);
    const added = toolValue(edit(tools, other.version, [write("t2", "two")], { title: "Rewrite both", changeId: first.changeId }));
    expect(added.changeId).toBe(first.changeId);
    // What the later write says replaces what the earlier one said, where it says something.
    expect(tools.changes.list()).toEqual([
      {
        id: first.changeId,
        title: "Rewrite both",
        request: "Shorten it",
        summary: "Shortened the title.",
        parts: ["s1", "s2"].map((id) => ({ key: `slide:${id}`, members: [`slide:${id}`], applied: true, editedSince: false })),
      },
      expect.objectContaining({ id: other.changeId, title: "Another" }),
    ]);
  });

  it("tells the agent what is still in the deck and what the person took back, by whichever way", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "one"), write("t2", "two")]));
    const listed = () => toolValue(tools.execute("read_deck", {})).changes;
    expect(listed()).toEqual([{ id: changeId, title: "Rewrite", applied: { slides: ["s1", "s2"] } }]);
    expect(tools.changes.revert(changeId, ["slide:s1"])).toBe(true);
    expect(listed()).toEqual([{ id: changeId, title: "Rewrite", applied: { slides: ["s2"] }, takenBack: { slides: ["s1"] } }]);
    editor.undo();
    editor.undo();
    expect(listed()).toEqual([{ id: changeId, title: "Rewrite", takenBack: { slides: ["s1", "s2"] } }]);
    editor.redo();
    expect(listed()).toEqual([{ id: changeId, title: "Rewrite", applied: { slides: ["s1", "s2"] } }]);
    expect(toolValue(tools.execute("read_deck", { slideId: "s1" }))).not.toHaveProperty("changes");
  });

  it("keeps every change right through undo, take-backs and edits of the same content", () => {
    const { editor, tools } = setup();
    const change = (text: string) => {
      const { version } = toolValue(tools.execute("read_deck", { slideId: "s1" }));
      return toolValue(edit(tools, version, [write("t1", text)], { title: text })).changeId as string;
    };
    /** The titles of the changes that are in the document. */
    const applied = () =>
      tools.changes
        .list()
        .filter(({ parts }) => parts[0]!.applied)
        .map(({ title }) => title);
    const [first, second] = [change("A"), change("B")];
    expect(applied()).toEqual(["B", "A"]);
    editor.undo();
    expect(applied()).toEqual(["A"]);
    editor.undo();
    expect(applied()).toEqual([]);
    editor.redo();
    editor.redo();
    expect(applied()).toEqual(["B", "A"]);
    tools.changes.revert(second);
    tools.changes.revert(first);
    expect(applied()).toEqual([]);
    // Neither an edit of the person nor another change brings back what was taken back.
    editor.transact({ operations: [typed("t1", "person")] });
    expect(applied()).toEqual([]);
    expect(tools.changes.revert(second)).toBe(false);
    change("C");
    expect(applied()).toEqual(["C"]);
    // An edit of the person on top of a change leaves it applied.
    editor.transact({ operations: [typed("t1", "person again")] });
    expect(tools.changes.list()[0]).toMatchObject({ title: "C", parts: [{ applied: true, editedSince: true }] });
    expect(applied()).toEqual(["C"]);
  });

  it("follows the element of a change that the person moved to another slide", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent")]));
    editor.transact({ operations: [{ type: "moveElement", elementId: "t1", slideId: "s2", parentId: null, index: 1 }] });
    editor.transact({ operations: [typed("t1", "text 1")] });
    expect(tools.changes.parts(changeId)).toMatchObject([{ applied: false }]);
  });

  it("takes a change back after a later edit, keeps the other edits, and is undone as one step", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent"), write("t2", "agent")]));
    editor.transact({ operations: [typed("t2", "person"), typed("t3", "person")] });
    const before = editor.deck;
    expect(toolValue(tools.execute("revert_change", { changeId }))).toEqual({
      version: 3,
      changeId,
      status: "taken-back",
      takenBack: { slides: ["s1", "s2"] },
      editedSince: { slides: ["s2"] },
    });
    expect(texts(editor.deck)).toEqual(["text 1", "text 2", "person"]);
    editor.undo();
    expect(editor.deck).toEqual(before);
  });

  it("takes back some slides, and says without an error that a change is already taken back", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent"), write("t2", "agent")]));
    const revert = (extra: object = {}) => toolValue(tools.execute("revert_change", { changeId, ...extra }));
    expect(revert({ slideIds: ["s2"] })).toMatchObject({ status: "taken-back", takenBack: { slides: ["s2"] } });
    expect(texts(editor.deck)).toEqual(["agent", "text 2", "text 3"]);
    expect(revert({ slideIds: ["s2"] })).toMatchObject({ version: 2, status: "already-taken-back" });
    expect(revert()).toMatchObject({ status: "taken-back", takenBack: { slides: ["s1"] } });
    expect(revert()).toMatchObject({ version: 3, status: "already-taken-back" });
  });

  it("takes the whole change back, also a master that only another write of the change uses", () => {
    const { editor, tools } = setup();
    const start = editor.deck;
    const { changeId, version } = toolValue(edit(tools, 0, [{ type: "addStandardMaster", id: "m" }]));
    const layoutId = editor.deck.masterLayouts!.at(-1)!.id;
    toolValue(edit(tools, version, [{ type: "applyMasterLayout", slideId: "s1", layoutId }], { changeId }));
    expect(tools.changes.revert(changeId)).toBe(true);
    expect(editor.deck).toEqual(start);
  });

  it("refuses to take back a layout that the person uses by now, changes nothing, and still lists the change", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [{ type: "addStandardMaster", id: "m" }]));
    const layoutId = editor.deck.masterLayouts!.at(-1)!.id;
    editor.transact({ operations: applyMasterLayout(editor.deck, "s1", layoutId) });
    const { deck, version } = editor;
    const missing = expect.arrayContaining([expect.objectContaining({ severity: "error", code: "missing-layout" })]);
    expect(toolError(tools.execute("revert_change", { changeId }))).toMatchObject({
      code: "invalid-document",
      diagnostics: missing,
    });
    expect(() => tools.changes.revert(changeId)).toThrow("The change could not be taken back.");
    expect(tools.changes.takeBack(changeId)).toMatchObject({ operations: null, errors: missing });
    expect([editor.deck, editor.version]).toEqual([deck, version]);
    expect(tools.changes.parts(changeId)).toMatchObject([{ key: "deck", applied: true }]);
    // The view can still compare it, and once the slide has another layout, the change goes.
    expect(tools.changes.compare(changeId)?.parts).toMatchObject([{ key: "deck", applied: true }]);
    editor.transact({ operations: [{ type: "setSlideProps", slideId: "s1", props: { masterLayoutId: null } }] });
    expect(toolValue(tools.execute("revert_change", { changeId }))).toMatchObject({ status: "taken-back" });
    expect(tools.changes.parts(changeId)).toMatchObject([{ key: "deck", applied: false }]);
  });

  it("brings back an image whose slide the change deleted", () => {
    const deck = createDeck();
    deck.assets.push({ id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 8, pixelHeight: 4 });
    deck.slides = [createSlide("s", [createImage("picture", "photo", createFrame(0, 0, 100, 50))]), createSlide("rest")];
    const editor = new Editor(deck);
    const tools = createDeckTools(editor);
    const { changeId } = toolValue(
      edit(tools, 0, [
        { type: "deleteSlide", slideId: "s" },
        { type: "deleteAsset", assetId: "photo" },
      ]),
    );
    expect(editor.deck.assets).toEqual([]);
    tools.changes.revert(changeId);
    expect(editor.deck).toEqual(deck);
  });

  it("needs a title for the list, and leaves out a request or a summary that says nothing", () => {
    const { tools } = setup();
    for (const title of ["", " "])
      expect(toolError(edit(tools, 0, [write("t1", "agent")], { title })), JSON.stringify(title)).toMatchObject({
        code: "invalid-input",
        diagnostics: expect.arrayContaining([expect.objectContaining({ path: ["title"] })]),
      });
    const { changeId, version } = toolValue(edit(tools, 0, [write("t1", "agent")], { request: "", summary: " " }));
    const listed = () => toolValue(tools.execute("read_deck", {})).changes;
    expect(listed()).toEqual([{ id: changeId, title: "Rewrite", applied: { slides: ["s1"] } }]);
    // An empty text of a further write does not remove what an earlier one said.
    const next = toolValue(edit(tools, version, [write("t1", "again")], { changeId, request: "Shorter" }));
    toolValue(edit(tools, next.version, [write("t1", "more")], { changeId, request: "" }));
    expect(listed()).toMatchObject([{ request: "Shorter" }]);
  });

  it("lists a write that a host commits after another edit came first", async () => {
    const { editor, tools } = setup();
    const commit = async (proposal: Parameters<typeof editor.accept>[0]) => {
      editor.transact({ operations: [typed("t2", "person")] });
      return editor.accept(proposal).ok;
    };
    const { changeId } = toolValue(
      await tools.executeAsync("edit_deck", { baseVersion: 0, title: "Late", edits: [write("t1", "agent")] }, { commit }),
    );
    expect(tools.changes.list()).toMatchObject([{ id: changeId, parts: [{ applied: true, editedSince: false }] }]);
    expect(tools.changes.revert(changeId)).toBe(true);
    expect(texts(editor.deck)).toEqual(["text 1", "person", "text 3"]);
  });

  it("returns the version that has the write when another edit came first, and keeps each version as it was", async () => {
    const { editor, tools } = setup();
    const commit = async (proposal: Parameters<typeof editor.accept>[0]) => {
      editor.transact({ operations: [typed("t2", "person")] });
      const { ok } = editor.accept(proposal);
      editor.transact({ operations: [typed("t3", "person")] });
      return ok;
    };
    const late = await tools.executeAsync("edit_deck", { baseVersion: 0, title: "Late", edits: [write("t1", "agent")] }, { commit });
    expect(toolValue(late).version).toBe(2);
    // The change holds what the write did, without the edits around it.
    const { before, after } = tools.changes.get(toolValue(late).changeId)!.steps[0]!;
    expect([texts(before), texts(after)]).toEqual([
      ["text 1", "person", "text 3"],
      ["agent", "person", "text 3"],
    ]);
    // Version 1 has the person's edit and not the write, so an edit on it conflicts with the write.
    expect(toolError(edit(tools, 1, [write("t1", "again")])).code).toMatch(/edit-conflict|base-unavailable/);
  });

  it("tells its followers of a change that arrives and of every later change of the document", () => {
    const { editor, tools } = setup();
    const events: (ChangeLogEvent & { applied: boolean[] })[] = [];
    editor.transact({ operations: [typed("t3", "person")] });
    const stop = tools.changes.subscribe((event) =>
      events.push({ ...event, applied: tools.changes.list().flatMap(({ parts }) => parts.map((part) => part.applied)) }),
    );
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent")]));
    editor.undo();
    expect(events).toEqual([{ arrived: { id: changeId, slides: ["s1"] }, applied: [true] }, { applied: [false] }]);
    stop();
    editor.redo();
    expect(events).toHaveLength(2);
  });
});

describe("with a host", () => {
  /** A host that stores each write before the Editor commits it. */
  const host = (editor: Editor, extra: DeckToolsHost = {}) => {
    const stored: Deck[] = [];
    const commit = vi.fn(async (proposal: Parameters<NonNullable<DeckToolsHost["commit"]>>[0]) => {
      if (editor.version !== proposal.version) return false;
      stored.push(proposal.preview!);
      return editor.accept(proposal).ok;
    });
    return { stored, commit, host: { commit, ...extra } };
  };
  const call = (tools: Tools, on: DeckToolsHost, edits: unknown[]) =>
    tools.executeAsync("edit_deck", { baseVersion: 0, title: "Rewrite", edits }, on);

  it("measures a write, waits for the person, and commits it once", async () => {
    const { editor, tools } = setup();
    const order: string[] = [];
    const { stored, host: on } = host(editor, {
      measure: async (proposal) => {
        order.push(`measure ${texts(proposal.preview!)[0]}`);
        return [{ type: "setSlideProps", slideId: "s1", props: { notes: "measured" } }];
      },
      settle: async () => {
        order.push("settle");
      },
    });
    const result = toolValue(await call(tools, on, [write("t1", "agent")]));
    expect(order).toEqual(["measure agent", "settle"]);
    expect(stored).toEqual([editor.deck]);
    expect(editor.deck.slides[0]!.notes).toBe("measured");
    expect(tools.changes.list()).toMatchObject([{ id: result.changeId, parts: [{ applied: true }] }]);
    // What the host measured belongs to the change, so it goes back with it.
    await tools.executeAsync("revert_change", { changeId: result.changeId }, on);
    expect(editor.deck.slides[0]!.notes).toBe("");
    expect(order).toEqual(["measure agent", "settle", "settle"]);
  });

  it("keeps what the person finishes while the write waits: other content merges, and the same content wins", async () => {
    for (const [target, code] of [
      ["t2", undefined],
      ["t1", "edit-conflict"],
    ] as const) {
      const { editor, tools } = setup();
      let waiting = true;
      const { commit, host: on } = host(editor, {
        settle: async () => {
          if (waiting) editor.transact({ operations: [typed(target, "person")] });
          waiting = false;
        },
      });
      const result = await call(tools, on, [write("t1", "agent")]);
      if (code) expect(toolError(result).code).toBe(code);
      else expect(toolValue(result).version).toBe(2);
      expect(texts(editor.deck)).toEqual(code ? ["person", "text 2", "text 3"] : ["agent", "person", "text 3"]);
      expect(commit).toHaveBeenCalledTimes(code ? 0 : 1);
    }
  });

  it("measures again on the document that changed meanwhile, and gives up when it never rests", async () => {
    const { editor, tools } = setup();
    let edits = 0;
    const { commit, host: on } = host(editor, {
      measure: async () => {
        editor.transact({ operations: [typed("t2", `person ${++edits}`)] });
        return [];
      },
    });
    expect(toolError(await call(tools, on, [write("t1", "agent")])).code).toBe("editor-busy");
    expect(commit).not.toHaveBeenCalled();
    expect(texts(editor.deck)[0]).toBe("text 1");
  });

  it("registers the images that the host read with the edits that place them, and refuses those the agent registers", async () => {
    const { editor, tools } = setup();
    const asset = { id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 8, pixelHeight: 4 } as const;
    const place = { type: "addImage", slideId: "s1", id: "picture", assetId: "photo", rect: { x: 0, y: 0, width: 80, height: 40 } };
    expect(toolError(edit(tools, 0, [{ type: "insertAsset", index: 0, asset }, place])).code).toBe("asset-not-imported");
    const wrong = await tools.executeAsync(
      "edit_deck",
      { baseVersion: 0, title: "Photo", edits: [{ ...place, slideId: "none" }] },
      { assets: [asset] },
    );
    expect(toolError(wrong)).toMatchObject({ index: 0, error: expect.stringContaining("edits[0]") });
    expect(editor.deck.assets).toEqual([]);
    const placed = await tools.executeAsync("edit_deck", { baseVersion: 0, title: "Photo", edits: [place] }, { assets: [asset] });
    expect(placed.isError, placed.content).toBe(false);
    expect(editor.deck.assets).toEqual([asset]);
  });

  it("names the slides that each write changed, not those of the writes before it", () => {
    const { tools } = setup();
    const arrived: ChangeLogEvent["arrived"][] = [];
    tools.changes.subscribe((event) => arrived.push(event.arrived));
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent")]));
    toolValue(edit(tools, 1, [write("t3", "agent"), { type: "moveSlide", slideId: "s2", index: 0 }], { changeId }));
    expect(arrived.filter(Boolean)).toEqual([
      { id: changeId, slides: ["s1"] },
      { id: changeId, slides: ["s3"] },
    ]);
  });

  it("compares the document with what taking back each part would leave, without changing it", () => {
    const { editor, tools } = setup();
    const added = { type: "insertSlide", index: 3, slide: createSlide("new") };
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent"), write("t2", "agent"), added]));
    editor.transact({ operations: [typed("t1", "agent and person")] });
    tools.changes.revert(changeId, ["slide:s2"]);
    tools.changes.revert(changeId, ["slide:new"]);
    const { deck } = editor;
    const comparison = tools.changes.compare(changeId)!;
    expect(editor.deck).toBe(deck);
    expect(comparison).toMatchObject({
      id: changeId,
      title: "Rewrite",
      version: editor.version,
      parts: [
        { key: "slide:s1", applied: true, editedSince: true, gone: [] },
        { key: "slide:s2", applied: false, operations: [], gone: [] },
        { key: "slide:new", applied: false, operations: [], gone: [{ id: "new" }] },
      ],
    });
    // The operations lead to the document that the revert makes.
    const [{ operations }] = comparison.parts as [{ operations: Operation[] }, ...unknown[]];
    const without = operations.reduce((next, op) => applyOperation(next, op).deck, deck);
    expect(tools.changes.revert(changeId, ["slide:s1"])).toBe(true);
    expect(without).toEqual(editor.deck);
    expect(tools.changes.compare("c99")).toBeUndefined();
  });
});

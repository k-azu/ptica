import {
  createDeck,
  createFrame,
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
  it("groups consecutive writes, stores both snapshots and splits at an intervening edit", () => {
    const { editor, tools } = setup();
    const original = editor.deck;
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "first")]));
    const next = toolValue(edit(tools, 1, [write("t2", "second")], { changeId }));
    expect(next.changeId).toBe(changeId);
    const after = editor.deck;
    editor.transact({ operations: [typed("t3", "mine")] });
    const mine = editor.deck;
    const last = toolValue(edit(tools, editor.version, [write("t1", "third")], { changeId }));
    expect(last.changeId).not.toBe(changeId);
    expect(tools.changes.list().map((c) => c.id)).toEqual([last.changeId, changeId]);
    expect(tools.changes.compare(last.changeId)?.before).toBe(mine);
    editor.undo();
    expect(editor.deck).toEqual(mine);
    editor.undo();
    expect(editor.deck).toEqual(after);
    editor.undo();
    expect(editor.deck).toEqual(original);
    editor.redo();
    expect(editor.deck).toEqual(after);
    expect(tools.changes.compare(changeId)).toMatchObject({ before: original, deck: after, latest: false });
    expect(tools.definitions.map((tool) => tool.name)).not.toContain("revert_change");
  });

  it("starts a new undo step after undo and redo even for the same request", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "first")]));
    editor.undo();
    editor.redo();
    const before = editor.deck;
    const last = toolValue(edit(tools, editor.version, [write("t2", "next")], { changeId }));
    expect(last.changeId).not.toBe(changeId);
    editor.undo();
    expect(editor.deck).toEqual(before);
  });
  it("starts a new run once the host ends the last one, such as at a save, so that each run is one undo step", () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "first")]));
    tools.changes.endRun();
    const second = toolValue(edit(tools, 1, [write("t2", "second")], { changeId }));
    expect(second.changeId).not.toBe(changeId);
    const third = toolValue(edit(tools, 2, [write("t3", "third")], { changeId: second.changeId }));
    expect(third.changeId).toBe(second.changeId);
    editor.undo();
    expect(editor.deck).toEqual(tools.changes.compare(second.changeId)!.before);
  });

  it("keeps the undo step of a run together when the run ended while the host measured its first write", async () => {
    const { editor, tools } = setup();
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "first")]));
    const host: DeckToolsHost = {
      measure: async () => {
        tools.changes.endRun();
        return [];
      },
    };
    const input = { baseVersion: 1, title: "Rewrite", changeId, edits: [write("t2", "second")] };
    const second = toolValue(await tools.executeAsync("edit_deck", input, host));
    expect(second.changeId).not.toBe(changeId);
    const keys: (string | undefined)[] = [];
    editor.subscribe(({ mergeKey }) => keys.push(mergeKey));
    const third = toolValue(edit(tools, 2, [write("t3", "third")], { changeId: second.changeId }));
    expect(third.changeId).toBe(second.changeId);
    // A host merges by this key, and it has the second write under the key that the write was made with.
    expect(keys).toEqual([`ai:${changeId}`]);
  });

  it("tells the agent which changes the user undid, through redo and edits on either side", () => {
    const { editor, tools } = setup();
    const undone = () => toolValue(tools.execute("read_deck", {})).changes.map((change: { undone?: true }) => change.undone ?? false);
    toolValue(edit(tools, 0, [write("t1", "first")]));
    editor.transact({ operations: [typed("t2", "person")] });
    toolValue(edit(tools, 2, [write("t3", "second")]));
    expect(undone()).toEqual([false, false]);
    editor.undo();
    expect(undone()).toEqual([true, false]);
    editor.undo();
    editor.undo();
    expect(undone()).toEqual([true, true]);
    editor.redo();
    expect(undone()).toEqual([true, false]);
    editor.undo();
    // An undo of what the person wrote after that does not bring the undone changes back.
    editor.transact({ operations: [typed("t1", "person")] });
    editor.transact({ operations: [typed("t2", "person")] });
    editor.undo();
    expect(undone()).toEqual([true, true]);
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
    expect(listed()).toEqual([{ id: changeId, title: "Rewrite", version, slides: ["s1"] }]);
    // An empty text of a further write does not remove what an earlier one said.
    const next = toolValue(edit(tools, version, [write("t1", "again")], { changeId, request: "Shorter" }));
    toolValue(edit(tools, next.version, [write("t1", "more")], { changeId, request: "" }));
    expect(listed()).toMatchObject([{ request: "Shorter" }]);
  });

  it("orders history by commit even when the first host response arrives last", async () => {
    const { editor, tools } = setup();
    const commit = async (proposal: Parameters<typeof editor.accept>[0]) => {
      const { ok } = editor.accept(proposal);
      toolValue(edit(tools, 1, [write("t2", "next")]));
      return ok;
    };
    toolValue(await tools.executeAsync("edit_deck", { baseVersion: 0, title: "First", edits: [write("t1", "first")] }, { commit }));
    expect(tools.changes.list()).toMatchObject([
      { version: 2, latest: true },
      { version: 1, latest: false },
    ]);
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
    expect(tools.changes.list()).toMatchObject([{ id: changeId, latest: true }]);
    editor.undo();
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
    const events: ChangeLogEvent[] = [];
    const stop = tools.changes.subscribe((event) => events.push(event));
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent")]));
    editor.undo();
    expect(events).toEqual([{ arrived: { id: changeId, slides: ["s1"], elsewhere: false } }, {}]);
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
    expect(tools.changes.list()).toMatchObject([{ id: result.changeId, latest: true }]);
    // What the host measured belongs to the change, so it goes back with it.
    editor.undo();
    expect(editor.deck.slides[0]!.notes).toBe("");
    expect(order).toEqual(["measure agent", "settle"]);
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

  it("names what each write changed, on the slides and elsewhere, not what the writes before it did", () => {
    const { tools } = setup();
    const arrived: ChangeLogEvent["arrived"][] = [];
    tools.changes.subscribe((event) => arrived.push(event.arrived));
    const { changeId } = toolValue(edit(tools, 0, [write("t1", "agent")]));
    toolValue(edit(tools, 1, [write("t3", "agent"), { type: "moveSlide", slideId: "s2", index: 0 }], { changeId }));
    expect(arrived.filter(Boolean)).toEqual([
      { id: changeId, slides: ["s1"], elsewhere: false },
      { id: changeId, slides: ["s3"], elsewhere: true },
    ]);
  });
});

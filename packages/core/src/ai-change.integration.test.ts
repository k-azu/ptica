// Taking one change of an agent back from a document that was edited since. The named cases say what a person sees; the
// randomized histories check what holds whatever the agent and the person did.
import {
  type AiChange,
  type AiChangeStep,
  addConnector,
  addSection,
  addSlide,
  addStandardMaster,
  applyMasterLayout,
  applyOperation,
  type ChangeState,
  changeState,
  changeTableAxis,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createMasterLayout,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  deleteMasterLayout,
  deleteSection,
  deleteSlideMaster,
  duplicateElements,
  Editor,
  getTextBody,
  groupElements,
  headerFooterElement,
  insertText,
  locateElement,
  moveBy,
  moveSection,
  type Operation,
  OperationError,
  renameSection,
  replaceTextRange,
  revertOperations,
  type SlideElement,
  setDefaultMasterLayout,
  setHeaderFooter,
  setPageNumbering,
  setParagraphStyle,
  setPlainText,
  setTextStyle,
  standingWithout,
  textLength,
  ungroupElements,
  upsertMasterLayout,
  upsertSlideMaster,
  validateDeck,
  writtenMembers,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";
import { memoizeOnSnapshot } from "./snapshot.ts";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
const box = (id: string, value: string, y = 0) => createShape(id, "rect", createFrame(0, y, 900000, 300000), { text: text(value) });
const set = (elementId: string, value: string): Operation => ({ type: "setElementProps", elementId, props: { text: text(value) } });
const moveTo = (elementId: string, x: number): Operation => ({
  type: "setElementProps",
  elementId,
  props: { frame: createFrame(x, 0, 900000, 300000) },
});

/** Slides s1, s2 and so on, each with a title t and a body b. */
function open(slides = 3): Editor {
  const deck = createEmptyDeck();
  for (let i = 1; i <= slides; i++) deck.slides.push(createSlide(`s${i}`, [box(`t${i}`, `title ${i}`), box(`b${i}`, `body ${i}`, 400000)]));
  return new Editor(deck);
}

/** A write of the agent, as a host commits it and records it. */
function write(editor: Editor, operations: Operation[]): AiChangeStep | undefined {
  const before = editor.deck;
  const proposal = editor.propose({ baseVersion: editor.version, operations, origin: "llm" });
  if (!proposal.operations || !editor.accept(proposal).ok) return undefined;
  return { before, after: editor.deck, operations: proposal.operations };
}
function change(editor: Editor, ...writes: Operation[][]): AiChange {
  return { id: "c1", title: "Change", steps: writes.map((operations) => write(editor, operations)!) };
}
function person(editor: Editor, ...operations: Operation[]): void {
  expect(editor.transact({ operations })).toMatchObject({ ok: true });
}
function revert(editor: Editor, taken: AiChange, keys?: string[]): void {
  const { operations, refused } = revertOperations(taken, editor.deck, keys);
  expect(refused).toEqual([]);
  person(editor, ...operations);
}
const plain = (deck: Deck, id: string, cellId?: string) =>
  getTextBody(deck, id, cellId)
    .paragraphs.map((p) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join(""))
    .join("\n");
/** The slides with the text of their elements, and how far each moved to the right. */
const show = (editor: Editor) =>
  editor.deck.slides
    .map(({ id, elements }) => {
      const parts = elements.map(
        (el) => `${el.type === "shape" && el.text ? plain(editor.deck, el.id) : el.id}${el.frame.x ? `@${el.frame.x}` : ""}`,
      );
      return `${id}[${parts.join("|")}]`;
    })
    .join(" ");
/** The state of each part: in the document, in the document with later edits, or taken back. */
const states = (editor: Editor, taken: AiChange) =>
  Object.fromEntries(
    changeState(taken, editor.deck).parts.map((part) => [
      part.key,
      part.applied ? (part.editedSince ? "edited" : "applied") : "taken back",
    ]),
  );

describe("taking a change back", () => {
  it("keeps what the person edited elsewhere on the slide", () => {
    const editor = open(1);
    const taken = change(editor, [set("t1", "AI")]);
    person(editor, set("b1", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1|mine]");
    expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
  });

  it("returns text that the person also edited to what it was before the change, and says so before", () => {
    const editor = open(1);
    const taken = change(editor, [set("t1", "AI")]);
    person(editor, set("t1", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:s1": "edited" });
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1|body 1]");
  });

  it("never mixes two texts when the change was typed into a text that the person edited later", () => {
    const editor = open(1);
    const taken = change(editor, insertText(editor.deck, { elementId: "t1" }, 0, "The agent wrote a long "));
    person(editor, ...replaceTextRange(editor.deck, { elementId: "t1" }, 0, 23, "My "));
    expect(plain(editor.deck, "t1")).toBe("My title 1");
    revert(editor, taken);
    expect(plain(editor.deck, "t1")).toBe("title 1");
  });

  it("keeps a later move of the shape whose text the change wrote", () => {
    const editor = open(1);
    const taken = change(editor, [set("t1", "AI")]);
    person(editor, moveTo("t1", 5));
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1@5|body 1]");
  });

  it("follows a shape that the person moved to another slide", () => {
    const editor = open(2);
    const taken = change(editor, [set("t1", "AI")]);
    person(editor, { type: "moveElement", elementId: "t1", slideId: "s2", parentId: null, index: 0 });
    expect(states(editor, taken)["slide:s1"]).not.toBe("taken back");
    revert(editor, taken);
    expect(show(editor)).toBe("s1[body 1] s2[title 1|title 2|body 2]");
    expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
  });

  it("takes one slide back and leaves the others", () => {
    const editor = open();
    const taken = change(editor, [set("t1", "AI"), set("t2", "AI"), set("t3", "AI")]);
    person(editor, set("t1", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:s1": "edited", "slide:s2": "applied", "slide:s3": "applied" });
    revert(editor, taken, ["slide:s2"]);
    expect(show(editor)).toBe("s1[mine|body 1] s2[title 2|body 2] s3[AI|body 3]");
    expect(states(editor, taken)).toEqual({ "slide:s1": "edited", "slide:s2": "taken back", "slide:s3": "applied" });
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1|body 1] s2[title 2|body 2] s3[title 3|body 3]");
  });

  it("removes a slide that the change added, also one edited since", () => {
    const editor = open();
    const taken = change(editor, [{ type: "insertSlide", index: 1, slide: createSlide("n", [box("nt", "new")]) }]);
    person(editor, { type: "insertSlide", index: 0, slide: createSlide("h") }, set("nt", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:n": "edited" });
    revert(editor, taken);
    expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["h", "s1", "s2", "s3"]);
  });

  it("brings a deleted slide back to its place, and a moved one", () => {
    const editor = open(4);
    const deleted = change(editor, [{ type: "deleteSlide", slideId: "s2" }]);
    const moved = change(editor, [{ type: "moveSlide", slideId: "s4", index: 0 }]);
    person(editor, { type: "insertSlide", index: 0, slide: createSlide("h") }, set("t4", "mine"));
    revert(editor, deleted);
    revert(editor, moved);
    expect(show(editor)).toBe("h[] s1[title 1|body 1] s2[title 2|body 2] s3[title 3|body 3] s4[mine|body 4]");
  });

  it("returns a theme, and keeps the edits of the slides", () => {
    const editor = open(1);
    const { accent1 } = editor.deck.theme.colors;
    const theme = { ...editor.deck.theme, colors: { ...editor.deck.theme.colors, accent1: "123456" } };
    const taken = change(editor, [{ type: "setDeckProps", props: { theme } }]);
    person(editor, set("t1", "mine"));
    expect(states(editor, taken)).toEqual({ deck: "applied" });
    revert(editor, taken);
    expect(editor.deck.theme.colors.accent1).toBe(accent1);
    expect(show(editor)).toBe("s1[mine|body 1]");
  });

  it("takes several writes of one change back, with an edit of the person between them", () => {
    const editor = open(2);
    const first = write(editor, [set("t1", "AI 1")])!;
    person(editor, set("b1", "mine"));
    const second = write(editor, [set("t1", "AI 2"), set("t2", "AI 2")])!;
    const taken: AiChange = { id: "c1", title: "Change", steps: [first, second] };
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied", "slide:s2": "applied" });
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1|mine] s2[title 2|body 2]");
  });

  it("takes an older change back under a newer one, and only where they do not meet without a warning", () => {
    const editor = open(2);
    const older = change(editor, [set("t1", "A"), set("t2", "A")]);
    const newer = change(editor, [set("t1", "B")]);
    expect(states(editor, older)).toEqual({ "slide:s1": "edited", "slide:s2": "applied" });
    revert(editor, older, ["slide:s2"]);
    revert(editor, newer);
    expect(show(editor)).toBe("s1[A|body 1] s2[title 2|body 2]");
    expect(states(editor, older)).toEqual({ "slide:s1": "applied", "slide:s2": "taken back" });
  });

  it("follows the undo and redo of the document, whoever made the change go", () => {
    const editor = open(1);
    const taken = change(editor, [set("t1", "AI")]);
    editor.undo();
    expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
    expect(revertOperations(taken, editor.deck)).toEqual({ operations: [], refused: [] });
    editor.redo();
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
    revert(editor, taken);
    editor.undo();
    expect(show(editor)).toBe("s1[AI|body 1]");
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
  });

  it("tells a change that was edited from one that was taken back and edited then", () => {
    const editor = open(1);
    const taken = change(editor, [set("t1", "AI")]);
    const applied = { deck: editor.deck, state: changeState(taken, editor.deck) };
    revert(editor, taken);
    const standing = standingWithout(taken, applied.state.standing);
    const takenBack = { deck: editor.deck, state: changeState(taken, editor.deck, standing) };
    person(editor, set("t1", "mine"));
    expect(changeState(taken, editor.deck, standing, takenBack).parts).toMatchObject([{ applied: false, editedSince: false }]);
    expect(revertOperations(taken, editor.deck, undefined, standing)).toEqual({ operations: [], refused: [] });
    expect(changeState(taken, editor.deck, applied.state.standing, applied).parts).toMatchObject([{ applied: true, editedSince: true }]);
    // What the person writes is theirs, also when it is the same.
    person(editor, set("t1", "AI"));
    expect(changeState(taken, editor.deck, standing, takenBack).parts).toMatchObject([{ applied: false, editedSince: false }]);
  });

  it("counts a change again whose content returns with a newer one that is taken back, also on a shape that moved since", () => {
    const editor = open(1);
    const older = change(editor, [set("t1", "A"), set("b1", "A")]);
    const newer = change(editor, [set("t1", "B")]);
    revert(editor, older);
    // The same text by the person is not what returns.
    person(editor, moveTo("t1", 5), set("b1", "A"));
    const standing = standingWithout(older, changeState(older, editor.deck).standing);
    const before = { deck: editor.deck, state: changeState(older, editor.deck, standing) };
    expect(before.state.parts).toMatchObject([{ applied: false }]);
    revert(editor, newer);
    expect(show(editor)).toBe("s1[A@5|A]");
    const again = changeState(older, editor.deck, standing, { ...before, tookBack: true });
    expect(again.parts).toMatchObject([{ applied: true }]);
    person(editor, ...revertOperations(older, editor.deck, undefined, again.standing).operations);
    expect(show(editor)).toBe("s1[title 1@5|body 1]");
  });

  it("takes back only the writes that stand", () => {
    const editor = open(1);
    const first = write(editor, [set("t1", "AI 1")])!;
    editor.undo();
    person(editor, set("t1", "mine"));
    const second = write(editor, [set("t1", "mine, by AI")])!;
    const taken: AiChange = { id: "c1", title: "Change", steps: [first, second] };
    const standing = [new Set<never>(), writtenMembers(second)];
    expect(changeState(taken, editor.deck, standing).parts).toMatchObject([{ applied: true, editedSince: false }]);
    person(editor, ...revertOperations(taken, editor.deck, undefined, standing).operations);
    expect(show(editor)).toBe("s1[mine|body 1]");
  });

  describe("brings back what a later edit removed because nothing used it", () => {
    const photo = { id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 } as const;
    const picture = createImage("p", "photo", createFrame(0, 0, 100000, 100000));
    const withPicture = () => {
      const editor = open(2);
      person(
        editor,
        { type: "insertAsset", index: 0, asset: photo },
        { type: "insertAsset", index: 1, asset: { ...photo, id: "other", uri: "asset:other" } },
        { type: "insertElement", slideId: "s1", parentId: null, index: 2, element: picture },
      );
      return editor;
    };
    const cleanup: Operation = { type: "deleteAsset", assetId: "photo" };

    it.each([
      ["a deleted slide with its image", { type: "deleteSlide", slideId: "s1" }],
      ["a deleted picture", { type: "deleteElement", elementId: "p" }],
      ["a replaced picture", { type: "setElementProps", elementId: "p", props: { assetId: "other" } }],
    ] satisfies [string, Operation][])("%s, whoever removed the image", (_, operation) => {
      const editor = withPicture();
      const start = editor.deck;
      const taken = change(editor, [operation]);
      person(editor, cleanup);
      expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
      revert(editor, taken);
      expect(editor.deck).toEqual(start);
      expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
    });

    it("the slide alone, when another write of the same change removed the image", () => {
      const editor = withPicture();
      const start = editor.deck;
      const taken = change(editor, [{ type: "deleteSlide", slideId: "s1" }], [cleanup]);
      revert(editor, taken, ["slide:s1"]);
      expect(editor.deck).toEqual(start);
      const whole = withPicture();
      revert(whole, change(whole, [{ type: "deleteSlide", slideId: "s1" }], [cleanup]));
      expect(whole.deck).toEqual(start);
    });

    it("a slide with its layout, master and the image of the layout", () => {
      const editor = open(2);
      person(editor, ...addStandardMaster(editor.deck, "master"), { type: "insertAsset", index: 0, asset: photo });
      const layouts = editor.deck.masterLayouts!.map((layout, i) =>
        i === 1
          ? {
              ...layout,
              background: { kind: "image" as const, assetId: "photo", crop: { left: 0, top: 0, right: 0, bottom: 0 }, alpha: 100000 },
            }
          : layout,
      );
      person(editor, { type: "setDeckProps", props: { masterLayouts: layouts } });
      person(editor, ...applyMasterLayout(editor.deck, "s1", layouts[1]!.id));
      const start = editor.deck;
      const taken = change(editor, [{ type: "deleteSlide", slideId: "s1" }]);
      person(editor, ...deleteMasterLayout(editor.deck, layouts[1]!.id), cleanup);
      expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
      revert(editor, taken);
      expect(editor.deck).toEqual(start);
    });

    it("but not for a picture that is gone itself", () => {
      const editor = withPicture();
      const taken = change(editor, [{ type: "setElementProps", elementId: "p", props: { assetId: "other" } }]);
      person(editor, { type: "deleteElement", elementId: "p" }, cleanup);
      expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
      expect(revertOperations(taken, editor.deck)).toEqual({ operations: [], refused: [] });
    });
  });

  describe("with layouts", () => {
    /** Slides without a layout, beside a master with its layouts. */
    const withMaster = () => {
      const editor = open(2);
      person(editor, ...addStandardMaster(editor.deck, "m"));
      return editor;
    };
    const layoutNames = (editor: Editor) => editor.deck.masterLayouts!.map(({ name }) => name);

    it("takes back only the layouts that the change made or edited", () => {
      const editor = withMaster();
      const [first, , ...rest] = layoutNames(editor);
      const steps = [
        write(editor, upsertMasterLayout(editor.deck, { ...editor.deck.masterLayouts![0]!, name: "AI" }))!,
        write(editor, createMasterLayout(editor.deck, "m", "made", "AI too"))!,
      ];
      const taken: AiChange = { id: "c1", title: "Change", steps };
      person(editor, ...upsertMasterLayout(editor.deck, { ...editor.deck.masterLayouts![1]!, name: "mine" }));
      person(editor, ...createMasterLayout(editor.deck, "m", "own", "mine too"));
      expect(layoutNames(editor)).toEqual(["AI", "mine", ...rest, "AI too", "mine too"]);
      revert(editor, taken);
      expect(layoutNames(editor)).toEqual([first, "mine", ...rest, "mine too"]);
      expect(states(editor, taken)).toEqual({ deck: "taken back" });
    });

    it("brings the default layout back with its master, which the person deleted once the change named another", () => {
      const editor = withMaster();
      person(editor, ...setDefaultMasterLayout(editor.deck, "m.layout1"));
      const start = editor.deck;
      const steps = [write(editor, addStandardMaster(editor.deck, "ai"))!];
      steps.push(write(editor, setDefaultMasterLayout(editor.deck, "ai.layout1"))!);
      const taken: AiChange = { id: "c1", title: "Change", steps };
      person(editor, ...deleteSlideMaster(editor.deck, "m"));
      revert(editor, taken);
      expect(editor.deck.defaultMasterLayoutId).toBe("m.layout1");
      expect(editor.deck.masters!.map(({ id }) => id)).toEqual(["m"]);
      expect(editor.deck.masterLayouts!.map(({ id }) => id)).toEqual(["m.layout1"]);
      expect(editor.deck).toMatchObject({ slides: start.slides });
    });

    it("returns the layout of a slide while the person uses an image that came with the new one", () => {
      const editor = withMaster();
      person(editor, ...applyMasterLayout(editor.deck, "s1", "m.layout1"));
      const start = editor.deck.slides[0];
      const picture = (id: string): Operation => {
        const element = createImage(id, "photo", createFrame(0, 0, 100000, 100000));
        return { type: "insertElement", slideId: id === "ai" ? "s1" : "s2", parentId: null, index: 0, element };
      };
      const asset = { id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 } as const;
      const layout = applyMasterLayout(editor.deck, "s1", "m.layout2");
      const taken = change(editor, [...layout, { type: "insertAsset", index: 0, asset }, picture("ai")]);
      person(editor, picture("mine"));
      revert(editor, taken);
      expect(editor.deck.slides[0]).toEqual(start);
      expect([locateElement(editor.deck, "mine")?.slideIndex, editor.deck.assets]).toEqual([1, [asset]]);
      expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
    });

    it("refuses to take back a layout that the person uses by now, and still lists it", () => {
      const editor = withMaster();
      const taken = change(editor, [...createMasterLayout(editor.deck, "m", "made", "AI"), set("t1", "AI")]);
      person(editor, ...applyMasterLayout(editor.deck, "s2", "made"));
      expect(states(editor, taken)).toEqual({ deck: "applied", "slide:s1": "applied" });
      const { refused } = revertOperations(taken, editor.deck);
      expect(refused).toContainEqual(expect.objectContaining({ severity: "error", code: "missing-layout" }));
      // The rest of the change can go alone, and the layout once nothing else uses it.
      revert(editor, taken, ["slide:s1"]);
      expect(states(editor, taken)).toEqual({ deck: "applied", "slide:s1": "taken back" });
      person(editor, ...applyMasterLayout(editor.deck, "s2", "m.layout1"));
      revert(editor, taken);
      expect(layoutNames(editor)).not.toContain("AI");
      expect(states(editor, taken)).toEqual({ deck: "taken back", "slide:s1": "taken back" });
    });

    it("takes a layout and a later write that uses it back together", () => {
      const editor = withMaster();
      const start = editor.deck;
      const steps = [write(editor, createMasterLayout(editor.deck, "m", "made", "AI"))!];
      steps.push(write(editor, applyMasterLayout(editor.deck, "s1", "made"))!, write(editor, [set("t2", "AI")])!);
      const taken: AiChange = { id: "c1", title: "Change", steps };
      expect(states(editor, taken)).toEqual({ "slide:s1+deck": "applied", "slide:s2": "applied" });
      revert(editor, taken, ["slide:s1+deck"]);
      expect(show(editor)).toBe("s1[title 1|body 1] s2[AI|body 2]");
      expect(editor.deck.masterLayouts).toEqual(start.masterLayouts);
    });
  });

  it("takes an element back that the change deleted on one slide and made again on another", () => {
    const editor = open(2);
    const steps = [write(editor, [{ type: "deleteElement", elementId: "t1" }])!];
    steps.push(write(editor, [{ type: "insertElement", slideId: "s2", parentId: null, index: 0, element: box("t1", "moved") }])!);
    const taken: AiChange = { id: "c1", title: "Change", steps };
    expect(states(editor, taken)).toEqual({ "slide:s1+slide:s2": "applied" });
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1|body 1] s2[title 2|body 2]");
  });

  it("leaves a new copy alone after the person deleted the one that the change wrote in", () => {
    const editor = open(1);
    const copy = () => {
      person(editor, ...duplicateElements(editor.deck, ["t1"]));
      return editor.deck.slides[0]!.elements.at(-1)!.id;
    };
    const first = copy();
    const taken = change(editor, [set(first, "AI")]);
    person(editor, { type: "deleteElement", elementId: first });
    person(editor, set(copy(), "mine"));
    expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
    revert(editor, taken);
    expect(show(editor)).toContain("|mine");
  });

  it("does nothing where the person removed what the change wrote", () => {
    const editor = open(2);
    const taken = change(editor, [set("t1", "AI"), set("t2", "AI")]);
    person(editor, { type: "deleteSlide", slideId: "s1" });
    expect(states(editor, taken)).toEqual({ "slide:s1": "taken back", "slide:s2": "applied" });
    revert(editor, taken);
    expect(show(editor)).toBe("s2[title 2|body 2]");
  });

  it("removes a shape that the person connected a line to, and keeps the line", () => {
    const editor = open(1);
    const added = createShape("n", "rect", createFrame(3000000, 0, 900000, 300000));
    const taken = change(editor, [{ type: "insertElement", slideId: "s1", parentId: null, index: 2, element: added }]);
    person(editor, ...addConnector(editor.deck, "line", "t1", "n"));
    revert(editor, taken);
    const line = locateElement(editor.deck, "line")!.element;
    expect(line.type === "shape" && line.connections).toMatchObject({ start: { elementId: "t1" } });
    expect(line.type === "shape" && line.connections?.end).toBeUndefined();
    expect(locateElement(editor.deck, "n")).toBeUndefined();
  });

  it("keeps an image that the person used elsewhere, and removes the one the change placed", () => {
    const editor = open(2);
    const frame = createFrame(0, 0, 100000, 100000);
    const asset = { id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 } as const;
    const taken = change(editor, [
      { type: "insertAsset", index: 0, asset },
      { type: "insertElement", slideId: "s1", parentId: null, index: 2, element: createImage("p1", "image", frame) },
    ]);
    person(editor, { type: "insertElement", slideId: "s2", parentId: null, index: 2, element: createImage("p2", "image", frame) });
    revert(editor, taken);
    expect([locateElement(editor.deck, "p1"), editor.deck.assets.length]).toEqual([undefined, 1]);
    expect(states(editor, taken)).toEqual({ "slide:s1": "taken back" });
  });

  it("removes a shape that the person moved out of a slide or a group of the change", () => {
    const editor = open(2);
    const slide = createSlide("n", [box("nt", "new"), createGroup("g", [box("x", "x"), box("y", "y", 400000)])]);
    const taken = change(editor, [{ type: "insertSlide", index: 1, slide }]);
    const out = (elementId: string): Operation => ({ type: "moveElement", elementId, slideId: "s1", parentId: null, index: 0 });
    person(editor, out("nt"), out("x"));
    expect(show(editor)).toBe("s1[x|new|title 1|body 1] n[g] s2[title 2|body 2]");
    expect(states(editor, taken)).toEqual({ "slide:n": "edited" });
    revert(editor, taken);
    expect(show(editor)).toBe("s1[title 1|body 1] s2[title 2|body 2]");
    expect(states(editor, taken)).toEqual({ "slide:n": "taken back" });
  });

  it("refuses to move a shape back into a group that is gone, unless the shape goes with an earlier write", () => {
    const grouped = createGroup("g", [box("x", "x"), box("y", "y", 400000)]);
    const out: Operation = { type: "moveElement", elementId: "x", slideId: "s1", parentId: null, index: 2 };
    const gone: Operation = { type: "deleteElement", elementId: "g" };
    const moved = open(2);
    person(moved, { type: "insertElement", slideId: "s2", parentId: null, index: 2, element: grouped });
    const moves = change(moved, [out]);
    person(moved, gone);
    expect(revertOperations(moves, moved.deck)).toMatchObject({ operations: [], refused: [{ code: "not-found" }] });
    expect(Object.values(states(moved, moves))).toEqual(["applied"]);

    const added = open(2);
    const adds = change(added, [{ type: "insertSlide", index: 1, slide: createSlide("n", [grouped]) }], [out]);
    person(added, gone);
    revert(added, adds);
    expect(show(added)).toBe("s1[title 1|body 1] s2[title 2|body 2]");
  });

  it("keeps the shapes of a group that the change made, on whatever slide they are", () => {
    const editor = open(2);
    person(editor, { type: "insertElement", slideId: "s1", parentId: null, index: 2, element: box("c1", "c", 800000) });
    const taken = change(editor, groupElements(editor.deck, ["t1", "b1", "c1"], "g"));
    person(editor, { type: "moveElement", elementId: "t1", slideId: "s2", parentId: null, index: 0 });
    revert(editor, taken);
    expect([locateElement(editor.deck, "g"), ...["t1", "b1", "c1"].map((id) => plain(editor.deck, id))]).toEqual([
      undefined,
      "title 1",
      "body 1",
      "c",
    ]);
  });

  it("removes a group whose last shape goes with the change", () => {
    const editor = open(1);
    const child = (id: string) => createShape(id, "rect", createFrame(0, 0, 100000, 100000));
    person(editor, { type: "insertElement", slideId: "s1", parentId: null, index: 2, element: createGroup("g", [child("old")]) });
    const taken = change(editor, [{ type: "insertElement", slideId: "s1", parentId: "g", index: 1, element: child("new") }]);
    person(editor, { type: "deleteElement", elementId: "old" });
    revert(editor, taken);
    expect(locateElement(editor.deck, "g")).toBeUndefined();
  });

  it("counts what the editor writes again for a new slide, its section and the page numbers, to that slide", () => {
    const editor = open(2);
    person(editor, ...addStandardMaster(editor.deck, "master"));
    person(editor, ...setPageNumbering(editor.deck, { enabled: true, start: 1 }));
    person(editor, ...addSlide(editor.deck, "last", 2));
    person(editor, ...addSection(editor.deck, "one", "One", "s1"));
    const taken = change(editor, [...addSlide(editor.deck, "n", 1), set("t1", "AI")]);
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied", "slide:n": "applied" });
    revert(editor, taken, ["slide:n"]);
    expect(editor.deck.sections!.map((section) => section.slideIds)).toEqual([["s1", "s2", "last"]]);
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied", "slide:n": "taken back" });
  });

  it("does not take a second write that adds slides to the sections for an edit of the person", () => {
    const editor = open(2);
    person(editor, ...addSection(editor.deck, "one", "One", "s1"));
    const first = write(editor, addSlide(editor.deck, "n1", 1))!;
    const second = write(editor, addSlide(editor.deck, "n2", 2))!;
    const taken: AiChange = { id: "c1", title: "Change", steps: [first, second] };
    person(editor, set("t1", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:n1": "applied", "slide:n2": "applied" });
    person(editor, { type: "setSlideProps", slideId: "n1", props: { notes: "mine" } });
    expect(states(editor, taken)).toEqual({ "slide:n1": "edited", "slide:n2": "applied" });
  });

  it("does not take new page numbers for an edit of the person", () => {
    const editor = open(2);
    person(editor, ...addStandardMaster(editor.deck, "master"));
    person(editor, ...setPageNumbering(editor.deck, { enabled: true, start: 1 }));
    const taken = change(editor, addSlide(editor.deck, "n", 1));
    person(editor, ...addSlide(editor.deck, "mine", 0));
    expect(states(editor, taken)).toEqual({ "slide:n": "applied" });
  });

  it("takes the footers back on the slides that the person added since, except one with a text of its own", () => {
    const footer = (value: string) =>
      ({ footer: { enabled: true, text: value }, date: { enabled: false, mode: "fixed", text: "" } }) as const;
    const footers = (editor: Editor) => editor.deck.slides.map((slide) => headerFooterElement(slide, "footer")?.id);
    const added = open(1);
    const adds = change(added, setHeaderFooter(added.deck, footer("AI")));
    person(added, ...addSlide(added.deck, "n", 1));
    person(added, ...addSlide(added.deck, "m", 2));
    person(added, ...setPlainText(added.deck, { elementId: "m-footer" }, "mine"));
    expect(footers(added)).toEqual(["s1-footer", "n-footer", "m-footer"]);
    revert(added, adds);
    expect(footers(added)).toEqual([undefined, undefined, "m-footer"]);

    const edited = open(1);
    person(edited, ...setHeaderFooter(edited.deck, footer("before")));
    const edits = change(edited, setHeaderFooter(edited.deck, footer("AI")));
    person(edited, ...addSlide(edited.deck, "n", 1));
    revert(edited, edits);
    expect(["s1-footer", "n-footer"].map((id) => plain(edited.deck, id))).toEqual(["before", "before"]);
  });

  it("does not take a slide that joins or leaves a section for an edit of the section", () => {
    const editor = open(4);
    const taken = change(editor, addSection(editor.deck, "ai", "By the agent", "s3"));
    person(editor, ...addSlide(editor.deck, "mine", 4));
    person(editor, { type: "deleteSlide", slideId: "s1" });
    expect(states(editor, taken)).toEqual({ deck: "applied" });
    person(editor, ...renameSection(editor.deck, "ai", "Mine"));
    expect(states(editor, taken)).toEqual({ deck: "edited" });
    revert(editor, taken);
    expect(editor.deck.sections).toBeUndefined();
  });

  describe("says that an edit of the person goes too", () => {
    /** The state of the only part once the person edited the document, which must agree with what taking it back does. */
    const after = (operations: (deck: Deck) => Operation[], edit: (deck: Deck) => Operation[], start = open(4)) => {
      const taken = change(start, operations(start.deck));
      person(start, ...edit(start.deck));
      const [state, ...others] = Object.values(states(start, taken));
      expect(others).toEqual([]);
      return state;
    };
    const withTable = () => {
      const editor = open(1);
      const element = createTable("t", createFrame(0, 0, 900000, 900000), 2, 2);
      person(editor, { type: "insertElement", slideId: "s1", parentId: null, index: 0, element });
      return editor;
    };
    const type = (cellId: string) => (deck: Deck) => setPlainText(deck, { elementId: "t", cellId }, cellId);
    const fill = (value: string): Operation => ({
      type: "setElementProps",
      elementId: "t1",
      props: { fill: { kind: "solid", color: { kind: "rgb", value } } },
    });

    it("but not for another property of the shape or another cell", () => {
      expect(
        after(
          () => [set("t1", "AI")],
          () => [moveTo("t1", 5), fill("FF0000")],
        ),
      ).toBe("applied");
      expect(after(type("t.r0c0"), type("t.r0c1"), withTable())).toBe("applied");
      expect(
        after(
          () => [{ type: "setSlideProps", slideId: "s1", props: { notes: "AI" } }],
          () => [{ type: "setSlideProps", slideId: "s1", props: { hidden: true } }],
        ),
      ).toBe("applied");
    });

    it("but not for the other parts of one write, also when they cannot be taken back apart", () => {
      const editor = open(4);
      const taken = change(editor, [
        { type: "deleteSlide", slideId: "s2" },
        { type: "moveSlide", slideId: "s4", index: 0 },
        set("t1", "AI"),
      ]);
      person(editor, set("t1", "mine"));
      expect(states(editor, taken)).toEqual({ "slide:s4+order": "applied", "slide:s2": "applied", "slide:s1": "edited" });
    });

    it("for the same property, the same cell, and the other axis of a move", () => {
      expect(
        after(
          () => [fill("0000FF")],
          () => [fill("FF0000")],
        ),
      ).toBe("edited");
      expect(after(type("t.r0c0"), (deck) => setPlainText(deck, { elementId: "t", cellId: "t.r0c0" }, "mine"), withTable())).toBe("edited");
      expect(
        after(
          (deck) => moveBy(deck, ["t1"], 5, 0),
          (deck) => moveBy(deck, ["t1"], 0, 5),
        ),
      ).toBe("edited");
    });

    it("for a slide that the person put in another section after the change did", () => {
      const editor = open(4);
      person(editor, ...addSection(editor.deck, "one", "One", "s1"));
      person(editor, ...addSection(editor.deck, "two", "Two", "s3"));
      const sections = (first: string[], second: string[]) => [
        { ...editor.deck.sections![0]!, slideIds: first },
        { ...editor.deck.sections![1]!, slideIds: second },
      ];
      const add: Operation = { type: "insertSlide", index: 2, slide: createSlide("n") };
      const shift: Operation = { type: "setDeckProps", props: { sections: sections(["s1"], ["s2", "n", "s3", "s4"]) } };
      expect(
        after(
          () => [add, shift],
          (deck) => addSection(deck, "mine", "Mine", "s2"),
          editor,
        ),
      ).toBe("edited");
    });

    it("for a footer that the person moved on a slide of their own", () => {
      const footer = { footer: { enabled: true, text: "AI" }, date: { enabled: false, mode: "fixed", text: "" } } as const;
      const editor = open(1);
      const taken = change(editor, setHeaderFooter(editor.deck, footer));
      person(editor, ...addSlide(editor.deck, "n", 1));
      expect(states(editor, taken)).toEqual({ "slide:s1+deck": "applied" });
      person(editor, moveTo("n-footer", 5));
      expect(states(editor, taken)).toEqual({ "slide:s1+deck": "edited" });
    });
  });

  it("does not take a write of another part of the change for an edit of the person", () => {
    const editor = open(4);
    person(editor, ...addSection(editor.deck, "one", "One", "s1"));
    person(editor, ...addSection(editor.deck, "two", "Two", "s3"));
    const taken = change(editor, [{ type: "deleteSlide", slideId: "s2" }], [{ type: "moveSlide", slideId: "s3", index: 0 }]);
    person(editor, set("t4", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:s2": "applied", "slide:s3+slide:s1+order": "applied" });
  });

  it("takes a section of the change back, and keeps the one that the person made since", () => {
    const editor = open(4);
    const taken = change(editor, addSection(editor.deck, "ai", "By the agent", "s2"));
    person(editor, ...addSection(editor.deck, "me", "Mine", "s4"));
    revert(editor, taken);
    expect(editor.deck.sections!.map((section) => [section.name, section.slideIds])).toEqual([["Mine", ["s1", "s2", "s3", "s4"]]]);
  });

  it("returns a section without slides that the change moved, beside an edit of another section", () => {
    const editor = open(2);
    const section = (id: string, slideIds: string[] = []) => ({ id, name: id, slideIds });
    person(editor, { type: "setDeckProps", props: { sections: [section("one", ["s1", "s2"]), section("empty"), section("last")] } });
    const taken = change(editor, moveSection(editor.deck, "empty", 0));
    person(editor, ...renameSection(editor.deck, "last", "mine"));
    expect(editor.deck.sections!.map(({ name }) => name)).toEqual(["empty", "one", "mine"]);
    revert(editor, taken);
    expect(editor.deck.sections!.map(({ name }) => name)).toEqual(["one", "empty", "mine"]);
  });

  it("brings an element back that refers to one on another slide", () => {
    const editor = open(2);
    const custom: SlideElement = {
      type: "custom",
      id: "custom",
      name: "",
      role: "none",
      description: "",
      extension: "test:chart",
      dataVersion: 1,
      frame: createFrame(0, 900000, 100000, 100000),
      data: {},
      references: { assets: {}, elements: { source: "t2" } },
    };
    person(editor, { type: "insertElement", slideId: "s1", parentId: null, index: 2, element: custom });
    const taken = change(editor, [{ type: "deleteElement", elementId: "custom" }]);
    person(editor, set("t1", "mine"));
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
    revert(editor, taken);
    expect(locateElement(editor.deck, "custom")?.element).toEqual(custom);
  });

  it("removes the row that the change added to a table", () => {
    const editor = open(1);
    person(editor, {
      type: "insertElement",
      slideId: "s1",
      parentId: null,
      index: 2,
      element: createTable("tbl", createFrame(0, 0, 900000, 900000), 2, 2),
    });
    const taken = change(editor, changeTableAxis(editor.deck, "tbl", "row", 0, "insert"));
    expect(states(editor, taken)).toEqual({ "slide:s1": "applied" });
    revert(editor, taken);
    const table = locateElement(editor.deck, "tbl")!.element;
    expect(table.type === "table" && [table.rows.length, table.columns.length]).toEqual([2, 2]);
  });
});

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

/** Four slides with a master, sections, a group, a line between two shapes, an image and a table. */
function sampleDeck(): Deck {
  const editor = open(4);
  const child = (id: string) => createShape(id, "rect", createFrame(0, 800000, 100000, 100000), { text: text(id) });
  person(
    editor,
    {
      type: "insertAsset",
      index: 0,
      asset: { id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 },
    },
    { type: "insertElement", slideId: "s1", parentId: null, index: 2, element: createGroup("g", [child("g1"), child("g2")]) },
    {
      type: "insertElement",
      slideId: "s2",
      parentId: null,
      index: 2,
      element: createImage("img", "asset", createFrame(0, 900000, 100000, 100000)),
    },
    {
      type: "insertElement",
      slideId: "s3",
      parentId: null,
      index: 2,
      element: createTable("tbl", createFrame(0, 900000, 900000, 900000), 2, 2),
    },
  );
  person(editor, ...addStandardMaster(editor.deck, "master"));
  person(editor, ...addConnector(editor.deck, "line", "t1", "b1"));
  person(editor, ...addSection(editor.deck, "sec1", "One", "s1"));
  person(editor, ...addSection(editor.deck, "sec2", "Two", "s3"));
  return editor.deck;
}

/** The cases of randomEdit that meet often. A history keeps to one of the lists, so that its few edits touch each other. */
const KINDS = {
  all: Array.from({ length: 35 }, (_, i) => i),
  slides: [0, 1, 2, 3, 6, 14, 15, 16, 19, 27],
  layouts: [0, 1, 17, 17, 18, 21, 22, 23, 24, 25, 26],
  shapes: [0, 1, 4, 5, 6, 6, 10, 13, 32, 33, 34],
  text: [7, 8, 9, 10, 11, 12, 20, 28, 29, 30, 31],
};

/** One valid edit of the document as it is, by the agent or by the person: `who` starts the IDs and the texts it makes. */
function randomEdit(deck: Deck, rand: () => number, who: string, kinds: readonly number[]): Operation[] {
  const pick = <T>(list: readonly T[]): T | undefined => list[Math.floor(rand() * list.length)];
  const id = () => `${who}${Math.floor(rand() * 1e9)}`;
  const elements: SlideElement[] = [];
  const visit = (list: readonly SlideElement[]) => {
    for (const element of list) {
      elements.push(element);
      if (element.type === "group") visit(element.children);
    }
  };
  for (const slide of deck.slides) visit(slide.elements);
  const slide = pick(deck.slides);
  const element = pick(elements);
  const texts = elements.filter((el) => el.type === "shape" && el.text);
  const tables = elements.filter((el) => el.type === "table");
  const shapes = elements.filter((el) => el.type === "shape" && el.geometry !== "line");
  const layouts = deck.masterLayouts ?? [];
  const section = pick(deck.sections ?? []);
  const target = pick(texts);
  const table = pick(tables);
  const layout = pick(layouts);
  const master = pick(deck.masters ?? []);
  const group = pick(elements.filter((el) => el.type === "group"));
  const wide = rand() < 0.5;
  switch (pick(kinds)) {
    case 0:
      return addSlide(deck, id(), Math.floor(rand() * (deck.slides.length + 1)));
    case 1:
      return slide && deck.slides.length > 2 ? [{ type: "deleteSlide", slideId: slide.id }] : [];
    case 2:
    case 3:
      return slide ? [{ type: "moveSlide", slideId: slide.id, index: Math.floor(rand() * deck.slides.length) }] : [];
    case 4:
      return element ? [{ type: "deleteElement", elementId: element.id }] : [];
    case 5: {
      const parentId = rand() < 0.3 && group ? group.id : null;
      const slideId = parentId ? deck.slides[locateElement(deck, parentId)!.slideIndex]!.id : slide!.id;
      return [{ type: "insertElement", slideId, parentId, index: Math.floor(rand() * 3), element: box(id(), who) }];
    }
    case 6:
      return element && slide ? [{ type: "moveElement", elementId: element.id, slideId: slide.id, parentId: null, index: 0 }] : [];
    case 7:
    case 8: {
      if (!target) return [];
      const length = textLength(getTextBody(deck, target.id));
      const from = Math.floor(rand() * (length + 1));
      return replaceTextRange(
        deck,
        { elementId: target.id },
        from,
        Math.min(length, from + Math.floor(rand() * 4)),
        `${who}${Math.floor(rand() * 99)}`,
      );
    }
    case 9:
      return target ? setPlainText(deck, { elementId: target.id }, id()) : [];
    case 10:
      return element ? moveBy(deck, [element.id], Math.floor(rand() * 100000), 0) : [];
    case 11:
      return table?.type === "table"
        ? changeTableAxis(deck, table.id, rand() < 0.5 ? "row" : "column", 0, rand() < 0.5 ? "insert" : "delete")
        : [];
    case 12: {
      const cell = table?.type === "table" ? pick(table.cells) : undefined;
      return cell ? insertText(deck, { elementId: table!.id, cellId: cell.id }, 0, who) : [];
    }
    case 13: {
      const [from, to] = [pick(shapes), pick(shapes)];
      return from && to && from !== to ? addConnector(deck, id(), from.id, to.id) : [];
    }
    case 14:
      return slide ? addSection(deck, id(), who, slide.id) : [];
    case 15:
      return section ? (rand() < 0.5 ? renameSection(deck, section.id, id()) : moveSection(deck, section.id, 0)) : [];
    case 16:
      return section && deck.sections!.length > 1 && section.slideIds.length < deck.slides.length ? deleteSection(deck, section.id) : [];
    case 17:
      return layout && slide ? applyMasterLayout(deck, slide.id, layout.id) : [];
    case 18: {
      if (wide && master) return createMasterLayout(deck, master.id, id(), who);
      const unused = layouts.filter((l) => l.id !== deck.defaultMasterLayoutId && !deck.slides.some((s) => s.masterLayoutId === l.id));
      return unused.length ? deleteMasterLayout(deck, pick(unused)!.id) : [];
    }
    case 19:
      return setPageNumbering(deck, { enabled: rand() < 0.7, start: Math.floor(rand() * 5) });
    case 20:
      return slide ? [{ type: "setSlideProps", slideId: slide.id, props: wide ? { notes: id() } : { hidden: rand() < 0.5 } }] : [];
    case 21:
      return layout ? upsertMasterLayout(deck, { ...layout, name: id() }) : [];
    case 22: {
      const lower = layout?.elements.map((el) => ({ ...el, frame: { ...el.frame, y: el.frame.y + 1000 } }));
      return layout ? upsertMasterLayout(deck, { ...layout, elements: lower! }) : [];
    }
    case 23:
      return master ? upsertSlideMaster(deck, { ...master, name: id() }) : [];
    case 24:
      return layout ? setDefaultMasterLayout(deck, layout.id) : [];
    case 25: {
      if (!master) return [];
      const [slideId, layoutId] = [id(), id()];
      const made = createMasterLayout(deck, master.id, layoutId, who);
      const next = made.reduce((at, op) => applyOperation(at, op).deck, deck);
      return [...made, ...addSlide(next, slideId, Math.floor(rand() * (deck.slides.length + 1)), layoutId)];
    }
    case 26:
      return wide ? addStandardMaster(deck, id()) : master ? deleteSlideMaster(deck, master.id) : [];
    case 27:
      return setHeaderFooter(deck, { footer: { enabled: rand() < 0.7, text: id() }, date: { enabled: false, mode: "fixed", text: "" } });
    case 28: {
      const accent1 = Math.floor(rand() * 0xffffff)
        .toString(16)
        .toUpperCase()
        .padStart(6, "0");
      return [{ type: "setDeckProps", props: { theme: { ...deck.theme, colors: { ...deck.theme.colors, accent1 } } } }];
    }
    case 29:
      return target ? setTextStyle(deck, { elementId: target.id }, wide ? { bold: true } : { italic: true }) : [];
    case 30:
      return target ? setParagraphStyle(deck, { elementId: target.id }, { align: wide ? "center" : "right" }) : [];
    case 31:
      return target ? [{ type: "setTextBodyProps", elementId: target.id, props: { anchor: wide ? "middle" : "bottom" } }] : [];
    case 32: {
      const [first, second] = slide?.elements ?? [];
      return first && second ? groupElements(deck, [first.id, second.id], id()) : [];
    }
    case 33:
      return group ? ungroupElements(deck, [group.id]) : [];
    default: {
      const assetId = id();
      return [
        {
          type: "insertAsset",
          index: 0,
          asset: { id: assetId, kind: "image", uri: `asset:${assetId}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 },
        },
        {
          type: "insertElement",
          slideId: slide!.id,
          parentId: null,
          index: 0,
          element: createImage(id(), assetId, createFrame(0, 0, 100000, 100000)),
        },
      ];
    }
  }
}

/** Edits that the document allows. A command that does not apply here, such as one on a cell that is gone, is skipped. */
function edit(
  editor: Editor,
  rand: () => number,
  who: string,
  commit: (operations: Operation[]) => void,
  kinds: readonly number[] = KINDS.all,
): void {
  let operations: Operation[];
  try {
    operations = randomEdit(editor.deck, rand, who, kinds);
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    return;
  }
  if (operations.length) commit(operations);
}

/**
 * Every value of a document by its place, worked out without the code under test. An object with an ID counts wherever it
 * is, and the runs of a paragraph are one value. The order and the sections of the slides are left out, and so is what the
 * editor writes by itself: page numbers, footers, and the ends of lines.
 */
const values = memoizeOnSnapshot((deck: Deck): Map<string, unknown> => {
  const found = new Map<string, unknown>();
  const visit = (key: string, value: unknown) => {
    if (typeof value !== "object" || value === null || /\.(inlines|connections)$/.test(key)) found.set(key, JSON.stringify(value));
    else
      for (const [name, each] of Object.entries(value)) {
        const id = Array.isArray(value) && each && typeof each === "object" && "id" in each ? String(each.id) : undefined;
        if (id === undefined) visit(`${key}.${name}`, each);
        else if (!/-(page-number|footer)(-\d+)?$/.test(id)) {
          found.set(`${id}.in`, key);
          visit(id, each);
        }
      }
  };
  const { sections, ...rest } = deck;
  visit("deck", { ...rest, sections: sections?.map(({ id, name }) => ({ id, name })) });
  for (const key of found.keys()) if (key.endsWith(".connections")) found.delete(key);
  return found;
});
/** The places whose values differ between two documents. */
function changedValues(before: Deck, after: Deck): string[] {
  const [a, b] = [values(before), values(after)];
  return [...new Set([...a.keys(), ...b.keys()])].filter((key) => a.get(key) !== b.get(key));
}

describe("working out a part again after an edit", () => {
  /** Whether the state of the only part is taken over as it was. */
  function kept(editor: Editor, operations: Operation[], edit: (deck: Deck) => Operation[]): boolean {
    const taken = change(editor, operations);
    const before = { deck: editor.deck, state: changeState(taken, editor.deck) };
    expect(before.state.parts).toHaveLength(1);
    person(editor, ...edit(editor.deck));
    const { parts, standing } = changeState(taken, editor.deck, before.state.standing, before);
    expect(parts).toEqual(changeState(taken, editor.deck, standing).parts);
    return parts[0] === before.state.parts[0];
  }
  const theme = (deck: Deck, accent1: string): Operation => {
    return { type: "setDeckProps", props: { theme: { ...deck.theme, colors: { ...deck.theme.colors, accent1 } } } };
  };

  it("is not needed where the edit cannot move it, whatever the part changed", () => {
    const typing = () => [set("t3", "mine")];
    const editor = open();
    expect(kept(open(), [set("t1", "AI")], typing)).toBe(true);
    expect(kept(open(), [theme(editor.deck, "123456")], typing)).toBe(true);
    expect(kept(open(), [{ type: "moveSlide", slideId: "s1", index: 1 }], typing)).toBe(true);
    expect(kept(open(), addSection(editor.deck, "one", "One", "s1"), typing)).toBe(true);
    expect(kept(open(), [set("t1", "AI")], (deck) => addSlide(deck, "n", 1))).toBe(true);
  });

  it("is needed where the edit can", () => {
    const editor = open();
    expect(kept(open(), [set("t1", "AI")], () => [moveTo("t1", 5)])).toBe(false);
    expect(kept(open(), [theme(editor.deck, "123456")], (deck) => [theme(deck, "654321")])).toBe(false);
    expect(kept(open(), [{ type: "moveSlide", slideId: "s1", index: 1 }], (deck) => addSlide(deck, "n", 1))).toBe(false);
    const layouts = open();
    person(layouts, ...addStandardMaster(layouts.deck, "m"));
    expect(kept(layouts, createMasterLayout(layouts.deck, "m", "made", "AI"), (deck) => applyMasterLayout(deck, "s2", "made"))).toBe(false);
  });
});

describe("random histories of an agent and a person", () => {
  const sample = sampleDeck();
  // Few histories edit a master on both sides, as seeds 13 and 18 do, or cannot put an element back, as seeds 47 and 57.
  it.each([1, 3, 5, 13, 15, 18, 20, 37, 47, 57])("really go when they are taken back, or stay listed (seed %i)", (seed) => {
    const rand = rng(seed);
    const seen = { clean: 0, edited: 0 };
    for (let trial = 0; trial < 30; trial++) {
      const editor = new Editor(sample);
      const kinds = Object.values(KINDS)[trial % 5]!;
      const steps: AiChangeStep[] = [];
      /** What the person changed last, and what the person changed at all. */
      const [mine, touched] = [new Set<string>(), new Set<string>()];
      for (let round = 0, rounds = 1 + Math.floor(rand() * 4); round < rounds; round++) {
        if (round === 0 || rand() < 0.4)
          edit(
            editor,
            rand,
            "ai",
            (operations) => {
              const step = write(editor, operations);
              if (!step || step.before === step.after) return;
              steps.push(step);
              for (const key of changedValues(step.before, step.after)) mine.delete(key);
            },
            kinds,
          );
        const before = editor.deck;
        edit(editor, rand, "me", (operations) => void editor.transact({ operations }), kinds);
        for (const key of changedValues(before, editor.deck)) {
          mine.add(key);
          touched.add(key);
        }
      }
      if (!steps.length) continue;
      const taken: AiChange = { id: "c1", title: "Change", steps };
      const current = editor.deck;
      let state = changeState(taken, current);
      const { parts } = state;
      const context = `seed ${seed}, trial ${trial}`;

      // A part alone, and then the rest.
      const one = parts[Math.floor(rand() * parts.length)]!.key;
      const applied = (key: string) => state.parts.find((part) => part.key === key)!.applied;
      let refusals = 0;
      for (const keys of [[one], undefined]) {
        const at = editor.deck;
        const { operations, refused } = revertOperations(taken, at, keys, state.standing);
        if (refused.length) {
          refusals++;
          expect((keys ?? parts.map((part) => part.key)).some(applied), context).toBe(true);
          continue;
        }
        if (keys) expect(operations.length > 0, context).toBe(applied(one));
        const result = editor.transact({ operations });
        expect(result, context).toMatchObject({ ok: true });
        expect(
          validateDeck(editor.deck).filter((d) => d.severity === "error"),
          context,
        ).toEqual([]);
        state = changeState(taken, editor.deck, standingWithout(taken, state.standing, keys));
        expect(
          state.parts.filter((part) => part.applied && (!keys || keys.includes(part.key))),
          context,
        ).toEqual([]);
        if (editor.deck === at) continue;
        const reverted = editor.deck;
        expect(editor.undo(), context).toMatchObject({ ok: true });
        expect(editor.deck, context).toEqual(at);
        expect(editor.redo(), context).toMatchObject({ ok: true });
        expect(editor.deck, context).toEqual(reverted);
      }
      if (refusals) continue;

      const [start, now, end] = [steps[0]!.before, current, editor.deck].map(values);
      const agent = new Set(steps.flatMap((step) => changedValues(step.before, step.after)));
      // Neither an ID, a name or a text of the agent is left, nor another value that nobody touched since. An image that the
      // change placed can stay for another picture, and what it deleted stays away when the person deleted the slide.
      const { assets, ...rest } = editor.deck;
      expect(JSON.stringify(rest).match(/\bai\d+/g), context).toBeNull();
      const kept = (key: string) => end!.has(key) && end!.get(key) === now!.get(key) && end!.get(key) !== start!.get(key);
      const left = [...agent].filter((key) => !touched.has(key) && kept(key) && !assets.some(({ id }) => key.startsWith(`${id}.`)));
      expect(left, context).toEqual([]);
      const edited = parts.some((part) => part.editedSince);
      seen[edited ? "edited" : "clean"]++;
      // A layout that the person deleted can come back with the slide that needs it.
      const lost = [...mine].filter((key) => now!.has(key) && end!.get(key) !== now!.get(key));
      if (!edited) expect(lost, context).toEqual([]);
      // Even with a warning, a layout, a master or a section that the change never touched stays as it is.
      const listed = ({ masters = [], masterLayouts = [], sections = [] }: Deck) => [...masters, ...masterLayouts, ...sections];
      for (const { id, name } of listed(current))
        if (!agent.has(`${id}.in`) && !agent.has(`${id}.name`))
          expect(listed(editor.deck), context).toContainEqual(expect.objectContaining({ id, name }));

      // Nothing is left to take back, also after the next edit of the person.
      const reverted = { deck: editor.deck, state };
      person(editor, { type: "setSlideProps", slideId: editor.deck.slides[0]!.id, props: { notes: "later" } });
      expect(changeState(taken, editor.deck, state.standing, reverted), context).toEqual(state);
    }
    expect(Math.min(seen.clean, seen.edited), "both kinds of history occur").toBeGreaterThan(0);
  });

  it.each([1, 2, 3])("give the same parts whether every edit works out all of them or only those it touched (seed %i)", (seed) => {
    const rand = rng(seed);
    for (let trial = 0; trial < 25; trial++) {
      const editor = new Editor(sample);
      const kinds = Object.values(KINDS)[trial % 5]!;
      const steps: AiChangeStep[] = [];
      for (let i = 0; i < 2; i++)
        edit(
          editor,
          rand,
          "ai",
          (operations) => {
            const step = write(editor, operations);
            if (step && step.before !== step.after) steps.push(step);
          },
          kinds,
        );
      if (!steps.length) continue;
      const taken: AiChange = { id: "c1", title: "Change", steps };
      let before: { deck: Deck; state: ChangeState } = { deck: editor.deck, state: changeState(taken, editor.deck) };
      for (let i = 0; i < 6; i++) {
        const last = before;
        const edits = [
          () => edit(editor, rand, "me", (operations) => void editor.transact({ operations }), kinds),
          () => void editor.undo(),
          () => void editor.redo(),
        ];
        (edits[Math.floor(rand() * 4)] ?? edits[0]!)();
        // A copy shares no slide with the document, so every part is worked out again.
        const all = changeState(taken, editor.deck, last.state.standing, { ...last, deck: structuredClone(last.deck) });
        before = { deck: editor.deck, state: changeState(taken, editor.deck, last.state.standing, last) };
        expect(before.state, `seed ${seed}, trial ${trial}, edit ${i}`).toEqual(all);
      }
    }
  });

  it("restore the document exactly when nobody edited it since", () => {
    const rand = rng(1);
    for (let trial = 0; trial < 100; trial++) {
      const editor = new Editor(sample);
      const steps: AiChangeStep[] = [];
      for (let i = 0; i < 3; i++)
        edit(editor, rand, "ai", (operations) => {
          const step = write(editor, operations);
          if (step) steps.push(step);
        });
      const taken: AiChange = { id: "c1", title: "Change", steps };
      expect(
        changeState(taken, editor.deck).parts.filter((part) => part.editedSince),
        `trial ${trial}`,
      ).toEqual([]);
      revert(editor, taken);
      expect(editor.deck, `trial ${trial}`).toEqual(sample);
    }
  });

  it("refuses a multi-step section revert that would introduce a duplicate ID instead of producing an invalid deck", () => {
    const editor = open(2);
    person(editor, ...addSection(editor.deck, "sec1", "One", "s1"));
    person(editor, ...addSection(editor.deck, "sec2", "Two", "s2"));
    const step1 = write(editor, deleteSection(editor.deck, "sec2"))!;
    const step2 = write(editor, renameSection(editor.deck, "sec1", "Renamed"))!;
    // The person creates an element whose ID collides with the deleted section sec2.
    person(editor, { type: "insertElement", slideId: "s1", parentId: null, index: 0, element: box("sec2", "collide") });
    const taken: AiChange = { id: "c-sec", title: "Sections", steps: [step1, step2] };
    const result = revertOperations(taken, editor.deck);
    expect(result.refused.some((d) => d.code === "duplicate-id")).toBe(true);
    if (result.operations.length) expect(editor.transact({ operations: result.operations }).ok).toBe(true);
  });

  it("recomputes incremental changeState when another slide adds a custom reference to the change's element", () => {
    const editor = open(2);
    const step = write(editor, [{ type: "insertElement", slideId: "s1", parentId: null, index: 0, element: box("nt", "init") }])!;
    const taken: AiChange = { id: "c-ref", title: "Add shape", steps: [step] };
    person(editor, { type: "setElementProps", elementId: "nt", props: { text: text("edited") } });
    const beforeDeck = editor.deck;
    const beforeState = changeState(taken, beforeDeck);
    // Add a custom element on s2 that references nt on s1.
    person(editor, {
      type: "insertElement",
      slideId: "s2",
      parentId: null,
      index: 0,
      element: {
        type: "custom",
        id: "ref-holder",
        name: "",
        role: "none",
        description: "",
        extension: "test:ref",
        dataVersion: 1,
        frame: createFrame(0, 0, 900000, 300000),
        data: {},
        references: { assets: {}, elements: { source: "nt" } },
      },
    });
    const full = changeState(taken, editor.deck, beforeState.standing);
    const incremental = changeState(taken, editor.deck, beforeState.standing, { deck: beforeDeck, state: beforeState });
    expect(incremental).toEqual(full);
  });
});

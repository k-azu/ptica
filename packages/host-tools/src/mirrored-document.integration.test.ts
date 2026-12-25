// A view edits its copy of a document while the host's session commits other changes. Both sides hear of each other
// later, in the order each sent its messages.
import {
  addConnector,
  applyOperation,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  Editor,
  getTextBody,
  insertText,
  locateElement,
  moveBy,
  type Operation,
  textLength,
  validateDeck,
} from "@ptica/core/app-api";
import { createSlideSdk } from "@ptica/sdk";
import { describe, expect, it } from "vitest";
import { type EditToSend, MirroredDocument } from "./mirrored-document.ts";
import { DocumentSession } from "./session.ts";
import { ToolError } from "./tool-error.ts";

const box = (id: string, y = 0) =>
  createShape(id, "rect", createFrame(0, y, 900000, 300000), { text: createTextBody([createParagraph([createTextRun(`(${id})`)])]) });
function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  for (let i = 1; i <= 3; i++) deck.slides.push(createSlide(`s${i}`, [box(`a${i}`), box(`b${i}`, 500000)]));
  return deck;
}
const plain = (deck: Deck, id: string) =>
  getTextBody(deck, id)
    .paragraphs.map((p) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join(""))
    .join("\n");

/** A session and a view of it, whose messages wait until `deliver` takes them. */
class Pair {
  readonly session = new DocumentSession(createSlideSdk(), sampleDeck(), async () => true);
  readonly mirror = new MirroredDocument(this.session.editor.version, this.session.editor.deck);
  view = new Editor(this.session.editor.deck);
  /** The person composes text or drags, so the view shows nothing new. */
  busy = false;
  lost = 0;
  /** How often the view heard that the host took an edit while an earlier change of the host waited to be shown. */
  overtaken = 0;
  /** The texts that the host refuses, as it does an edit that breaks a rule which the view does not know. */
  readonly refuses = new Set<string>();
  /** How often the view heard of a refusal while the person was busy. */
  refused = 0;
  readonly toHost: EditToSend[] = [];
  readonly toView: (() => void)[] = [];
  #sending = false;
  /** The edits that the host does not have. */
  #unsent = 0;

  /** The person edits what the view shows. */
  edit(operations: Operation[], mergeKey?: string): void {
    let committed: readonly Operation[] = [];
    const off = this.view.subscribe((event) => {
      committed = event.operations;
    });
    const result = this.view.transact({ operations });
    off();
    if (!result.ok) throw new Error(result.errors.map((error) => error.message).join());
    if (committed.length && this.mirror.edited(committed, { mergeKey })) this.#unsent++;
    this.send();
  }
  /** A change that commits in the host, such as an agent's write. */
  async commit(operations: Operation[], as: "patch" | "document" = "patch"): Promise<void> {
    const { editor } = this.session;
    const baseVersion = editor.version;
    let committed: readonly Operation[] = [];
    const off = editor.subscribe((event) => {
      committed = event.operations;
    });
    await this.session.apply(operations, baseVersion);
    off();
    if (editor.version === baseVersion) return;
    const { version, deck } = editor;
    this.toView.push(() => this.mirror.receive(as === "patch" ? { baseVersion, version, operations: committed } : { version, deck }));
  }
  /** Sends the oldest edit that the host does not have, one at a time. */
  send(): void {
    while (!this.#sending && this.#unsent) {
      const edit = this.mirror.next();
      if (this.mirror.takeLost()) this.lost++;
      if (!edit) {
        this.#unsent--;
        continue;
      }
      this.#sending = true;
      this.toHost.push(edit);
    }
  }
  /** Takes one message of one side. */
  async deliver(side: "host" | "view"): Promise<void> {
    if (side === "view") {
      this.toView.shift()?.();
      this.show();
      this.send();
      return;
    }
    const edit = this.toHost.shift();
    if (!edit) return;
    const { editor } = this.session;
    if ([...this.refuses].some((text) => JSON.stringify(edit.operations).includes(text))) {
      this.toView.push(() => {
        this.#sending = false;
        this.#unsent--;
        if (this.busy) this.refused++;
        this.mirror.refused();
      });
      return;
    }
    const planned = editor.propose({ baseVersion: editor.version, operations: edit.operations, origin: "user" }).operations;
    try {
      await this.session.apply(edit.operations, edit.baseVersion);
      const { version } = editor;
      this.toView.push(() => {
        this.#sending = false;
        this.#unsent--;
        if (this.mirror.version !== this.mirror.latest) this.overtaken++;
        this.mirror.accepted({ version, operations: planned! });
      });
    } catch (error) {
      if (!(error instanceof ToolError) || error.body.code !== "stale-write") throw error;
      this.toView.push(() => {
        this.#sending = false;
        this.mirror.returned();
      });
    }
  }
  show(): void {
    if (this.busy) return;
    const update = this.mirror.catchUp(this.view.deck);
    if (this.mirror.takeLost()) this.lost++;
    if (!update) return;
    if (update.operations) {
      expect(this.view.transact({ operations: update.operations, origin: "external" })).toMatchObject({ ok: true });
    } else {
      this.view = new Editor(update.deck);
      this.mirror.opened(this.view.deck);
    }
  }
  /** Takes all messages of both sides. */
  async exchange(): Promise<void> {
    while (this.toHost.length || this.toView.length) {
      await this.deliver("host");
      while (this.toView.length) await this.deliver("view");
    }
  }
  async settle(): Promise<void> {
    this.busy = false;
    this.show();
    await this.exchange();
    this.show();
  }
}

const type = (deck: Deck, id: string, at: number, text: string) => insertText(deck, { elementId: id }, at, text);
const set = (id: string, text: string): Operation => ({
  type: "setElementProps",
  elementId: id,
  props: { text: createTextBody([createParagraph([createTextRun(text)])]) },
});

describe("an edit that another change overtakes", () => {
  it("lands on the newer version beside it, and the view keeps showing it", async () => {
    const pair = new Pair();
    await pair.commit([set("b1", "agent")]);
    pair.edit(type(pair.view.deck, "a1", 4, "x"), "typing:a1");
    pair.edit(type(pair.view.deck, "a1", 5, "y"), "typing:a1");
    await pair.settle();
    for (const deck of [pair.session.editor.deck, pair.view.deck])
      expect([plain(deck, "a1"), plain(deck, "b1")]).toEqual(["(a1)xy", "agent"]);
  });

  it("wins over a change of the same text, and keeps the other changes of the shape", async () => {
    const pair = new Pair();
    await pair.commit([set("a1", "A much longer text"), ...moveBy(pair.session.editor.deck, ["a1"], 5000, 0)]);
    pair.edit(type(pair.view.deck, "a1", 4, "x"));
    await pair.settle();
    const { deck } = pair.session.editor;
    expect([plain(deck, "a1"), locateElement(deck, "a1")!.element.frame.x]).toEqual(["(a1)x", 5000]);
    expect(pair.lost).toBe(0);
  });

  it("is left out when its shape is gone, which is told once", async () => {
    const pair = new Pair();
    await pair.commit([{ type: "deleteElement", elementId: "a1" }]);
    pair.edit(type(pair.view.deck, "a1", 4, "x"));
    pair.edit([{ type: "setSlideProps", slideId: "s1", props: { notes: "mine" } }]);
    await pair.settle();
    const { deck } = pair.session.editor;
    expect([locateElement(deck, "a1"), deck.slides[0]!.notes, pair.lost]).toEqual([undefined, "mine", 1]);
    expect(pair.view.deck).toEqual(deck);
  });

  it("takes over what the rules of the host make of it, such as a line that follows both changes", async () => {
    const pair = new Pair();
    await pair.commit(addConnector(pair.session.editor.deck, "line", "a1", "b1"));
    await pair.settle();
    await pair.commit(moveBy(pair.session.editor.deck, ["a1"], 700000, 0));
    pair.edit(moveBy(pair.view.deck, ["b1"], 300000, 0));
    await pair.settle();
    const { deck } = pair.session.editor;
    expect([locateElement(deck, "a1")!.element.frame.x, locateElement(deck, "b1")!.element.frame.x]).toEqual([700000, 300000]);
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toEqual([]);
    expect(pair.view.deck).toEqual(deck);
  });
});

it("sends no image that an edit takes back while it waits, and one that the edit adds again", () => {
  const { mirror } = new Pair();
  const asset = (id: string) => ({ id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }) as const;
  const insert = (id: string): Operation => ({ type: "insertAsset", index: 0, asset: asset(id) });
  const mergeKey = "paste";
  mirror.edited([insert("logo"), insert("photo")], { mergeKey, images: { logo: Uint8Array.of(1), photo: Uint8Array.of(2) } });
  mirror.edited(
    ["photo", "logo"].map((assetId) => ({ type: "deleteAsset", assetId })),
    { mergeKey },
  );
  mirror.edited([insert("photo")], { mergeKey, images: { photo: Uint8Array.of(2) } });
  expect(mirror.next()!.images).toEqual({ photo: Uint8Array.of(2) });
});

describe("the messages of the host", () => {
  const deck = sampleDeck();
  const typed = (at: Deck, text: string) => type(at, "a1", 4, text);
  const after = (at: Deck, operations: Operation[]) => operations.reduce((next, op) => applyOperation(next, op).deck, at);

  it("sends an edit rebased while the person drags, and shows the other change after the drag", () => {
    const mirror = new MirroredDocument(1, deck);
    mirror.edited(typed(deck, "x"));
    expect(mirror.next()).toMatchObject({ baseVersion: 1 });
    mirror.receive({ baseVersion: 1, version: 2, operations: [set("a1", "A much longer text")] });
    mirror.returned();
    const again = mirror.next()!;
    expect(again.baseVersion).toBe(2);
    const committed = after(after(deck, [set("a1", "A much longer text")]), again.operations);
    expect(plain(committed, "a1")).toBe("(a1)x");
    mirror.accepted({ version: 3 });
    expect(mirror.version).toBe(1);
    const shown = after(deck, typed(deck, "x"));
    mirror.catchUp(shown);
    expect([mirror.version, mirror.next()]).toEqual([3, undefined]);
  });

  it("never shows an edit twice when a document that has it arrives before the reply", () => {
    const mirror = new MirroredDocument(1, deck);
    mirror.edited(typed(deck, "x"));
    mirror.next();
    const shown = after(deck, typed(deck, "x"));
    mirror.receive({ version: 3, deck: after(shown, [set("b1", "agent")]) });
    expect(mirror.catchUp(shown)).toBeUndefined();
    mirror.accepted({ version: 2 });
    const update = mirror.catchUp(shown)!;
    expect([plain(update.deck, "a1"), plain(update.deck, "b1"), mirror.version]).toEqual(["(a1)x", "agent", 3]);
  });

  it("takes a refused edit out of the view, and keeps the one after it", () => {
    const mirror = new MirroredDocument(1, deck);
    const [first, second] = [typed(deck, "x"), type(deck, "b1", 0, "y")];
    mirror.edited(first);
    mirror.next();
    mirror.edited(second);
    mirror.refused();
    const update = mirror.catchUp(after(after(deck, first), second))!;
    expect([plain(update.deck, "a1"), plain(update.deck, "b1")]).toEqual(["(a1)", "y(b1)"]);
    // No operations of the host lead there, so the view opens the document.
    expect(update.operations).toBeUndefined();
    expect(mirror.next()).toMatchObject({ baseVersion: 1, operations: second });
  });

  it("keeps an edit of the person that stands on a refused one until the view can show the document", () => {
    const mirror = new MirroredDocument(1, deck);
    let shown = deck;
    const edit = (operations: Operation[]) => {
      mirror.edited(operations);
      shown = after(shown, operations);
    };
    edit([{ type: "insertElement", slideId: "s1", parentId: null, index: 2, element: box("n", 900000) }]);
    mirror.next();
    // The person composes text, so the view still shows the shape that the host refused.
    mirror.refused();
    edit([set("n", "typed")]);
    edit([set("b1", "kept")]);
    expect(mirror.next()).toBeUndefined();
    expect(mirror.takeLost()).toBe(true);
    const update = mirror.catchUp(shown)!;
    expect(update.deck).toEqual(after(deck, [set("b1", "kept")]));
    expect(mirror.next()).toMatchObject({ baseVersion: 1, operations: [set("b1", "kept")] });
  });

  it("shows a change of the host that waited while the host took an edit of the same shape", () => {
    const mirror = new MirroredDocument(1, deck);
    // The person drags, so the change waits.
    const change = [set("a1", "agent"), set("b1", "agent")];
    mirror.receive({ baseVersion: 1, version: 2, operations: change });
    const remove: Operation = { type: "deleteElement", elementId: "a1" };
    mirror.edited([remove]);
    expect(mirror.next()).toMatchObject({ baseVersion: 2, operations: [remove] });
    mirror.accepted({ version: 3 });
    expect(mirror.catchUp(after(deck, [remove]))?.deck).toEqual(after(deck, [...change, remove]));
  });

  it("shows a change of the host that waited while the host took an edit beside it in the open editor", () => {
    const mirror = new MirroredDocument(1, deck);
    mirror.receive({ baseVersion: 1, version: 2, operations: [set("b1", "agent")] });
    mirror.edited(typed(deck, "x"));
    mirror.next();
    mirror.accepted({ version: 3 });
    // Opening the document again would end the text editing that the person goes on with.
    expect(mirror.catchUp(after(deck, typed(deck, "x")))?.operations).toEqual([set("b1", "agent")]);
  });

  it("asks for the whole document when a change is missing, and takes it", () => {
    const mirror = new MirroredDocument(1, deck);
    mirror.receive({ baseVersion: 2, version: 3, operations: [set("a1", "later")] });
    expect([mirror.behind, mirror.latest]).toEqual([true, 1]);
    const current = after(deck, [set("a1", "later")]);
    mirror.receive({ version: 3, deck: current });
    expect([mirror.behind, mirror.catchUp(deck)?.deck]).toEqual([false, current]);
    // A change that does not connect and turns out to change nothing leaves the version as it is.
    mirror.receive({ baseVersion: 8, version: 9, operations: [] });
    expect(mirror.behind).toBe(true);
    mirror.receive({ version: 3, deck: current });
    expect(mirror.behind).toBe(false);
  });

  it("sends typing with one merge key together until an undo", () => {
    const mirror = new MirroredDocument(1, deck);
    const typing = { mergeKey: "typing:a1" };
    expect(mirror.edited(typed(deck, "x"), typing)).toBe(true);
    expect(mirror.edited(typed(deck, "y"), typing)).toBe(false);
    mirror.endRun();
    expect(mirror.edited(typed(deck, "z"), typing)).toBe(true);
    expect(mirror.next()?.operations).toHaveLength(2);
  });
});

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

describe("random interleavings of the person, the agent and their messages", () => {
  // Seeds 56 and 88 delete a shape whose change by the agent still waits to be shown, and the host takes the deletion first.
  it.each([1, 2, 3, 4, 5, 6, 7, 8, 56, 88])("end in one document that holds each typed text once (seed %i)", async (seed) => {
    const rand = rng(seed);
    const pick = <T>(list: readonly T[]): T => list[Math.floor(rand() * list.length)]!;
    let [overtaken, refused] = [0, 0];
    for (let trial = 0; trial < 12; trial++) {
      const pair = new Pair();
      const typed: { token: string; id: string }[] = [];
      // An agent's text takes the place of what the person typed before it, and a refusal takes out what stands on it.
      const rewritten = new Set<string>();
      let count = 0;
      let touched = "";
      /** What the person edits: often what the agent changed last, which they may not see yet. */
      const target = () => {
        const { deck } = pair.view;
        return rand() < 0.5 && locateElement(deck, touched) ? touched : pick(deck.slides.flatMap((slide) => slide.elements)).id;
      };
      for (let step = 0; step < 40; step++) {
        const context = `seed ${seed}, trial ${trial}, step ${step}`;
        switch (Math.floor(rand() * 9)) {
          case 0:
          case 1:
          case 2: {
            const id = target();
            const token = `<${count++}>`;
            const at = textLength(getTextBody(pair.view.deck, id));
            pair.edit(type(pair.view.deck, id, pick([0, at]), token), rand() < 0.7 ? `typing:${id}` : undefined);
            typed.push({ token, id });
            if (rand() < 0.2) {
              pair.refuses.add(token);
              rewritten.add(id);
            }
            break;
          }
          case 3: {
            const { deck } = pair.view;
            const spare = deck.slides.flatMap((slide) => slide.elements).length > 3;
            const elementId = target();
            pair.edit(spare && rand() < 0.5 ? [{ type: "deleteElement", elementId }] : moveBy(deck, [elementId], 1000, 0));
            break;
          }
          case 4: {
            const { deck } = pair.session.editor;
            const slide = pick(deck.slides);
            const elements = deck.slides.flatMap((candidate) => candidate.elements);
            const element = pick(elements);
            touched = element.id;
            const operations: Operation[] = pick<() => Operation[]>([
              () => type(deck, element.id, 0, "agent "),
              () => {
                rewritten.add(element.id);
                return [set(element.id, "?")];
              },
              () => moveBy(deck, [element.id], 0, 1000),
              () => (elements.length > 3 ? [{ type: "deleteElement", elementId: element.id }] : []),
              () => [{ type: "insertElement", slideId: slide.id, parentId: null, index: 0, element: box(`n${step}`) }],
              () => [{ type: "moveSlide", slideId: slide.id, index: 0 }],
              () => [{ type: "setSlideProps", slideId: slide.id, props: { notes: context } }],
            ])();
            if (operations.length) await pair.commit(operations, rand() < 0.7 ? "patch" : "document");
            break;
          }
          case 5:
          case 6:
          case 7: {
            // One message arrives, or both sides hear of all that the other did, also while the person is busy.
            if (rand() < 0.5) await pair.exchange();
            else await pair.deliver(pick(["host", "view"]));
            break;
          }
          default:
            pair.busy = !pair.busy && rand() < 0.8;
            pair.show();
        }
      }
      await pair.settle();
      const context = `seed ${seed}, trial ${trial}`;
      const { deck } = pair.session.editor;
      expect(pair.view.deck, context).toEqual(deck);
      overtaken += pair.overtaken;
      refused += pair.refused;
      for (const { token, id } of typed)
        if (locateElement(deck, id)) {
          const times = plain(deck, id).split(token).length - 1;
          if (rewritten.has(id)) expect(times, `${context}: ${token} in ${id}`).toBeLessThan(2);
          else expect(times, `${context}: ${token} in ${id}`).toBe(1);
        }
    }
    // The histories reach what is hard to meet: a reply to an edit while an earlier change of the host waits to be shown,
    // and a refusal while the person is busy.
    expect(overtaken).toBeGreaterThan(10);
    expect(refused).toBeGreaterThan(3);
  });

  it("does not clear behind when a stale full-document snapshot arrives", () => {
    const start = createEmptyDeck();
    start.slides = [createSlide("s1")];
    const mirror = new MirroredDocument(2, start);
    // Receive a patch with a version gap (baseVersion 3 > latest 2) so mirror becomes behind.
    mirror.receive({ baseVersion: 3, version: 4, operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "gap" } }] });
    expect(mirror.behind).toBe(true);
    // A stale full snapshot (version 1 < latest 2) must not clear behind.
    mirror.receive({ version: 1, deck: start });
    expect(mirror.behind).toBe(true);
  });
});

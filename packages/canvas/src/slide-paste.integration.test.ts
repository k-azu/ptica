// @vitest-environment happy-dom
import {
  addSlide,
  createDeck,
  createFrame,
  createGroup,
  createImage,
  createSlide,
  type Deck,
  Editor,
  setPlainText,
  slideTheme,
} from "@ptica/core/app-api";
import { afterEach, expect, it, vi } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});
function mount(deck: Deck, images: Record<string, Uint8Array> = {}): SlideCanvas {
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), images });
  canvases.push(canvas);
  return canvas;
}
const LOGO = Uint8Array.of(1),
  PHOTO = Uint8Array.of(2);
/** A document of its own design, with a logo on its master and a photo on the first of its three slides. */
function foreign({ size, brand = "112233" }: { size?: Deck["slideSize"]; brand?: string } = {}) {
  const deck = createDeck();
  if (size) deck.slideSize = size;
  const master = deck.masters![0]!;
  master.theme = structuredClone(deck.theme);
  master.theme.colors.accent1 = brand;
  deck.assets = ["logo", "photo"].map((id) => ({
    id,
    kind: "image",
    uri: `asset:${id}`,
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  }));
  master.elements.push(createImage("master-logo", "logo", createFrame(0, 0, 100, 100)));
  const editor = new Editor(deck);
  for (const [i, id] of ["a", "b", "c"].entries()) {
    editor.transact({ operations: addSlide(editor.deck, id, i) });
    editor.transact({ operations: setPlainText(editor.deck, { elementId: editor.deck.slides[i]!.elements[0]!.id }, id) });
  }
  const element = createGroup("group", [createImage("img", "photo", createFrame(0, 0, 100, 100))]);
  editor.transact({ operations: [{ type: "insertElement", slideId: "a", parentId: null, index: 9, element }] });
  return { deck: editor.deck, images: { logo: LOGO, photo: PHOTO } };
}
function target(): SlideCanvas {
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "first", 0) });
  editor.transact({ operations: addSlide(editor.deck, "last", 1) });
  return mount(editor.deck);
}
/** The slides of a document as another window copies them. */
function copied(source: ReturnType<typeof foreign>, ids: string[]): string {
  const canvas = mount(source.deck, source.images);
  vi.spyOn(console, "error").mockImplementation(() => {});
  canvas.selectSlides(ids);
  canvas.clipboard.copySlides();
  return canvas.clipboard.slideClipboard!;
}
const accent = (canvas: SlideCanvas, index: number) => {
  const { deck } = canvas.editor;
  return slideTheme(deck, deck.slides[index]!).colors.accent1;
};

it("inserts slides of another document with their master and their images, as one step of undo", () => {
  const canvas = target();
  const before = canvas.editor.deck;
  expect(canvas.insertSlides(foreign(), ["c", "a"])).toBe(true);
  const { deck } = canvas.editor;
  expect(deck.slides).toHaveLength(4);
  expect([deck.slides[0]!.id, deck.slides[3]!.id, canvas.state.slideIndex]).toEqual(["first", "last", 1]);
  expect([deck.masters!.length, accent(canvas, 1), accent(canvas, 2)]).toEqual([2, "112233", "112233"]);
  expect(deck.assets.map(({ id }) => canvas.images.bytes(id)?.[0]).toSorted()).toEqual([1, 2]);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
  // Another document can have the same IDs. The images of what can be done again stay as they were.
  const added = deck.assets.map(({ id }) => id);
  canvas.insertSlides({ ...foreign(), images: { logo: Uint8Array.of(3), photo: Uint8Array.of(4) } }, ["a"]);
  for (const { id } of canvas.editor.deck.assets) expect(added).not.toContain(id);
});

it("asks how pasted slides look when they come from another design, and pastes them again in the same step of undo", () => {
  const canvas = target();
  const before = canvas.editor.deck;
  canvas.clipboard.pasteSlides(copied(foreign(), ["a", "b"]));
  const { slideIds } = canvas.clipboard.pastedSlides!;
  expect(canvas.clipboard.pastedSlides).toEqual({ slideIds, look: "source" });
  expect(canvas.editor.deck.slides.map(({ id }) => id)).toEqual(["first", ...slideIds, "last"]);
  expect([canvas.state.slides.ids, canvas.state.slideId]).toEqual([slideIds, slideIds[0]]);
  expect(accent(canvas, 1)).toBe("112233");
  const asCopied = canvas.editor.deck;

  canvas.selectSlide(2);
  canvas.clipboard.changePastedSlides({ look: "document" });
  const { deck } = canvas.editor;
  expect(canvas.clipboard.pastedSlides).toEqual({ slideIds, look: "document" });
  expect([deck.masters, deck.masterLayouts]).toEqual([before.masters, before.masterLayouts]);
  expect(deck.slides.map(({ id }) => id)).toEqual(["first", ...slideIds, "last"]);
  // Only the photo is of the slides, and the logo went with the master.
  expect(deck.assets.map(({ id }) => canvas.images.bytes(id))).toEqual([PHOTO]);
  // The person looked at the second slide, and still does.
  expect([canvas.state.slideId, canvas.state.slides.ids]).toEqual([slideIds[1], [slideIds[1]]]);

  canvas.clipboard.changePastedSlides({ look: "source" });
  expect(canvas.editor.deck.masters!.length).toBe(asCopied.masters!.length);
  expect(canvas.editor.deck.assets).toEqual(asCopied.assets);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
  expect([canvas.editor.canUndo, canvas.clipboard.pastedSlides]).toEqual([false, null]);
});

it("pastes slides of another size whole, or up to the edges", () => {
  const canvas = target();
  const { cx, cy } = canvas.editor.deck.slideSize;
  const source = foreign({ size: { cx: cy, cy } });
  canvas.clipboard.pasteSlides(copied(source, ["a"]));
  expect(canvas.clipboard.pastedSlides).toMatchObject({ look: "source", fit: "contain" });
  const width = () => canvas.editor.deck.slides[1]!.elements[0]!.frame.cx;
  const original = source.deck.slides[0]!.elements[0]!.frame.cx;
  expect(width()).toBe(original);
  canvas.clipboard.changePastedSlides({ fit: "cover" });
  expect(width()).toBe(Math.round((original * cx) / cy));
  expect(canvas.clipboard.pastedSlides).toMatchObject({ look: "source", fit: "cover" });
});

it("has nothing to ask about slides of the document, of the same design, or after another change", () => {
  const canvas = target();
  vi.spyOn(console, "error").mockImplementation(() => {});
  canvas.clipboard.copySlides();
  canvas.clipboard.pasteSlides(canvas.clipboard.slideClipboard!);
  expect([canvas.editor.deck.slides.length, canvas.clipboard.pastedSlides]).toEqual([3, null]);
  canvas.clipboard.pasteSlides(copied({ deck: createDeckWithSlide(), images: { logo: LOGO, photo: PHOTO } }, ["a"]));
  expect([canvas.editor.deck.slides.length, canvas.clipboard.pastedSlides]).toEqual([4, null]);

  const text = copied(foreign(), ["b"]);
  canvas.clipboard.pasteSlides(text);
  expect(canvas.clipboard.pastedSlides).not.toBeNull();
  canvas.execute([{ type: "setSlideProps", slideId: "first", props: { notes: "変更" } }], "ノート");
  expect(canvas.clipboard.pastedSlides).toBeNull();
  const { deck } = canvas.editor;
  canvas.clipboard.changePastedSlides({ look: "document" });
  expect(canvas.editor.deck).toBe(deck);
  // Beside slides of their own master, more of them look as those do.
  canvas.selectSlide(deck.slides.findIndex(({ id }) => id.startsWith("paste-") && accentOf(deck, id) === "112233"));
  canvas.clipboard.pasteSlides(text);
  expect(canvas.clipboard.pastedSlides).toBeNull();
  expect(canvas.editor.deck.masters).toHaveLength(2);
});
const accentOf = (deck: Deck, id: string) =>
  slideTheme(
    deck,
    deck.slides.find((slide) => slide.id === id)!,
  ).colors.accent1;
function createDeckWithSlide(): Deck {
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "a", 0) });
  return editor.deck;
}

it("changes nothing while editing is locked, and keeps the slides when another way fails", () => {
  const canvas = target();
  canvas.clipboard.pasteSlides(copied(foreign(), ["a"]));
  const { deck } = canvas.editor;
  canvas.lockEditing(true);
  canvas.clipboard.changePastedSlides({ look: "document" });
  expect(canvas.editor.deck).toBe(deck);
  canvas.lockEditing(false);
  const transact = vi.spyOn(canvas.editor, "transact");
  transact.mockReturnValueOnce({ ok: false, errors: [{ severity: "error", code: "refused", message: "Refused.", path: [] }] } as never);
  canvas.clipboard.changePastedSlides({ look: "document" });
  expect(transact).toHaveBeenCalledTimes(2);
  expect(canvas.editor.deck.slides.map(({ id }) => id)).toEqual(deck.slides.map(({ id }) => id));
  expect([accent(canvas, 1), canvas.clipboard.pastedSlides?.look]).toEqual(["112233", "source"]);
  canvas.undo();
  expect(canvas.editor.deck.slides).toHaveLength(2);
});

it("refuses an image without its bytes, and a slide that the source lacks, before it changes anything", () => {
  const canvas = target();
  const before = canvas.editor.deck;
  const { deck } = foreign();
  expect(() => canvas.insertSlides({ deck, images: { logo: LOGO } }, ["b", "a"])).toThrow(
    "The source has no image bytes for the asset: photo",
  );
  const empty = { ...createDeck(), slides: [createSlide("only")] };
  expect(() => canvas.insertSlides({ deck: empty, images: {} }, ["missing"])).toThrow("each once: missing");
  expect(canvas.editor.deck).toBe(before);
});

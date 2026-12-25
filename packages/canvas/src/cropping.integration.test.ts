// @vitest-environment happy-dom
// Cropping an image from its start to its end. It is one step of undo, however many edits it takes, and it can always
// go back to the picture as it was.
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  Editor,
  type ImageElement,
  locateElement,
  type Operation,
  points,
} from "@ptica/core/engine";
import { afterEach, describe, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

const CROP = { left: 20000, right: 20000, top: 25000, bottom: 25000 };
/** The slide is 960 by 540 CSS px here, so a point is a pixel. */
const at = (x: number, y: number, w: number, h: number, rest = {}) => ({
  ...createFrame(points(x), points(y), points(w), points(h)),
  ...rest,
});
const picture = (id: string, x: number, y: number, rest = {}, more: Partial<ImageElement> = {}): ImageElement => ({
  ...createImage(id, "p", at(x, y, 200, 100, rest), { crop: CROP }),
  ...more,
});

function mount() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "p", kind: "image", uri: "asset:p", mimeType: "image/png", pixelWidth: 60, pixelHeight: 40 });
  deck.slides.push(
    createSlide("s", [
      picture("img", 100, 100),
      picture("turned", 400, 100, { rot: 5400000, flipH: true }),
      picture("oval", 100, 300, {}, { geometry: "ellipse" }),
      createGroup("group", [picture("child", 400, 300), createShape("mate", "rect", at(650, 300, 50, 50))]),
      createShape("other", "rect", at(800, 100, 50, 50)),
    ]),
  );
  const editor = new Editor(deck);
  const root = document.body.appendChild(document.createElement("div"));
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  const slide = root.querySelector<HTMLElement>(".pg-canvas")!;
  slide.getBoundingClientRect = () => new DOMRect(0, 0, 960, 540);
  const image = (id = "img") => locateElement(editor.deck, id)!.element as ImageElement;
  const fire = (type: string, target: Element, x: number, y: number) =>
    target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: y }));
  const press = (target: Element) => {
    fire("pointerdown", target, 5, 5);
    fire("pointerup", target, 5, 5);
  };
  const drag = (target: Element, dx: number, dy: number) => {
    fire("pointerdown", target, 5, 5);
    fire("pointermove", slide, 5 + dx, 5 + dy);
    fire("pointerup", slide, 5 + dx, 5 + dy);
  };
  const doubleClick = (id: string) => {
    const node = slide.querySelector(`.cx-element[data-element-id="${id}"]`)!;
    for (const detail of [1, 2]) {
      fire("pointerdown", node, 5, 5);
      node.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true, button: 0, detail }));
      fire("pointerup", node, 5, 5);
    }
  };
  const key = (name: string) => {
    const event = new KeyboardEvent("keydown", { key: name, bubbles: true, cancelable: true });
    slide.dispatchEvent(event);
    return event.defaultPrevented;
  };
  const part = (name: string) => slide.querySelector<HTMLElement>(`.pg-overlay ${name}`)!;
  return {
    canvas,
    editor,
    slide,
    image,
    press,
    drag,
    doubleClick,
    key,
    kept: () => part(".pg-crop-kept"),
    cutOff: () => part(".pg-crop-cut-off"),
    edge: (name: string) => part(`[data-handle="crop:${name}"]`),
    element: (id: string) => slide.querySelector(`.cx-element[data-element-id="${id}"]`)!,
  };
}
/** Pans the picture, moves an edge of the frame and nudges the picture. */
function cropABit({ drag, kept, edge, key }: ReturnType<typeof mount>) {
  drag(kept(), 20, 10);
  drag(edge("left"), 30, 0);
  key("ArrowRight");
}

describe("starting", () => {
  it("starts with a double click on a picture, also on one in a group once the group is open", () => {
    const { canvas, doubleClick } = mount();
    doubleClick("img");
    expect(canvas.state).toMatchObject({ mode: { kind: "crop", elementId: "img" }, selection: ["img"] });
    canvas.exitMode();
    doubleClick("child");
    expect(canvas.state).toMatchObject({ mode: { kind: "select" }, selection: ["child"] });
    doubleClick("child");
    expect(canvas.state.mode).toEqual({ kind: "crop", elementId: "child" });
  });
});

describe("the picture in the frame", () => {
  it("shows the whole picture around the frame, and cuts the frame or its shape out of the part that is cut off", () => {
    const { canvas, cutOff, kept } = mount();
    canvas.startCropping("img");
    const whole = cutOff().querySelector("img")!.style;
    const px = [whole.left, whole.top, whole.width, whole.height].map((value) => Math.round(Number.parseFloat(value)));
    // 60% of the width and 50% of the height remain in a frame of 200 by 100.
    expect(px).toEqual([-67, -50, 333, 200]);
    expect(cutOff().style.clipPath).toMatch(/evenodd.*M0 0H200V100H0Z/);
    expect([kept().dataset.handle, cutOff().dataset.handle]).toEqual(["pan", "pan"]);
    canvas.exitMode();
    canvas.startCropping("oval");
    expect(cutOff().style.clipPath).toMatch(/evenodd.*[AC]/);
  });

  it("follows the pointer with the picture, also when it is turned and flipped or in a group", () => {
    const { canvas, drag, kept, cutOff, image } = mount();
    const moved = (id: string) => {
      const { crop, frame } = image(id);
      const width = frame.cx / ((100000 - crop.left - crop.right) / 100000);
      const height = frame.cy / ((100000 - crop.top - crop.bottom) / 100000);
      return [((CROP.left - crop.left) / 100000) * width, ((CROP.top - crop.top) / 100000) * height].map((emu) =>
        Math.round(emu / points(1)),
      );
    };
    canvas.startCropping("img");
    drag(kept(), 20, 10);
    expect(moved("img")).toEqual([20, 10]);
    drag(cutOff(), 20, 10);
    expect(moved("img")).toEqual([40, 20]);
    canvas.exitMode();
    // A quarter turn to the right and a flip: right on the slide is up in the picture, and down is left.
    canvas.startCropping("turned");
    drag(kept(), 20, 10);
    expect(moved("turned")).toEqual([-10, -20]);
    canvas.exitMode();
    canvas.startCropping("child");
    drag(kept(), 20, 10);
    expect(moved("child")).toEqual([20, 10]);
  });

  it("moves the picture with the arrow keys and leaves the frame in place", () => {
    const { canvas, key, image } = mount();
    const { frame } = image();
    canvas.startCropping("img");
    key("ArrowRight");
    expect(image().crop.left).toBeLessThan(CROP.left);
    expect(image().crop.top).toBe(CROP.top);
    expect(image().frame).toEqual(frame);
  });

  it("changes the frame with its handles and keeps the picture in place", () => {
    const { canvas, drag, edge, image } = mount();
    canvas.startCropping("img");
    drag(edge("left"), 30, 0);
    const { frame, crop } = image();
    expect([frame.x, frame.cx].map((emu) => Math.round(emu / points(1)))).toEqual([130, 170]);
    // 30 of the 333 px of the picture.
    expect(crop).toMatchObject({ ...CROP, left: 29000 });
  });
});

describe("ending", () => {
  const ENDS: [string, (mounted: ReturnType<typeof mount>) => void][] = [
    ["Enter", ({ key }) => void key("Enter")],
    ["exitMode", ({ canvas }) => canvas.exitMode("crop")],
    ["a press beside the picture", ({ press, slide }) => press(slide)],
    ["a press on the part that is cut off", ({ press, cutOff }) => press(cutOff())],
  ];
  it.each(ENDS)("keeps the cropping as one step of undo with %s, and the image stays selected", (_name, end) => {
    const mounted = mount();
    const { canvas, editor, image } = mounted;
    const before = image();
    canvas.startCropping("img");
    cropABit(mounted);
    const cropped = image();
    end(mounted);
    expect(canvas.state).toMatchObject({ mode: { kind: "select" }, selection: ["img"] });
    expect(image()).toEqual(cropped);
    canvas.undo();
    expect(image()).toEqual(before);
    expect(editor.canUndo).toBe(false);
    canvas.redo();
    expect(image()).toEqual(cropped);
  });

  it("ends with a press on another element, which that press selects", () => {
    const mounted = mount();
    mounted.canvas.startCropping("img");
    cropABit(mounted);
    const cropped = mounted.image();
    mounted.press(mounted.element("other"));
    expect(mounted.canvas.state).toMatchObject({ mode: { kind: "select" }, selection: ["other"] });
    expect(mounted.image()).toEqual(cropped);
  });

  it("goes on after a press on the picture in the frame", () => {
    const { canvas, press, kept } = mount();
    canvas.startCropping("img");
    press(kept());
    expect(canvas.state.mode.kind).toBe("crop");
  });

  it("goes back to the picture as it was with Escape, and leaves nothing to undo or redo", () => {
    const mounted = mount();
    const { canvas, editor, image, key } = mounted;
    const before = image();
    canvas.startCropping("img");
    cropABit(mounted);
    expect(key("Escape")).toBe(true);
    expect(canvas.state).toMatchObject({ mode: { kind: "select" }, selection: ["img"] });
    expect(image()).toEqual(before);
    expect([editor.canUndo, editor.canRedo]).toEqual([false, false]);
  });

  it("goes back with Escape also after someone else edited the document meanwhile, and keeps their edit", () => {
    const mounted = mount();
    const { canvas, editor, image, drag, kept } = mounted;
    const before = image();
    canvas.startCropping("img");
    drag(kept(), 20, 10);
    editor.transact({ origin: "agent", label: "agent", operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "n" } }] });
    drag(kept(), 20, 10);
    mounted.key("Escape");
    expect(image()).toEqual(before);
    expect(editor.deck.slides[0]!.notes).toBe("n");
  });

  it("cancels a drag with the first Escape and the cropping with the second", () => {
    const { canvas, image, slide, kept, key } = mount();
    const before = image();
    canvas.startCropping("img");
    const fire = (type: string, target: Element, x: number) =>
      target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 5 }));
    fire("pointerdown", kept(), 5);
    fire("pointermove", slide, 40);
    key("Escape");
    expect([canvas.state.mode.kind, image()]).toEqual(["crop", before]);
    key("Escape");
    expect(canvas.state.mode.kind).toBe("select");
  });
});

describe("edits from the panel meanwhile", () => {
  const crop = (left: number): Operation[] => [{ type: "setElementProps", elementId: "img", props: { crop: { ...CROP, left } } }];

  it("takes back a value that is dragged alone, and all of the cropping with Escape", () => {
    const { canvas, editor, image, key } = mount();
    canvas.startCropping("img");
    canvas.execute(crop(10000), "crop");
    canvas.execute(crop(12000), "crop", "field");
    canvas.execute(crop(14000), "crop", "field");
    expect(canvas.cancelEdits("field")).toBe(true);
    expect(image().crop.left).toBe(10000);
    key("Escape");
    expect(image().crop).toEqual(CROP);
    expect(editor.canUndo).toBe(false);
  });

  it("keeps an edit of anything else as a step of its own", () => {
    const { canvas, image } = mount();
    canvas.startCropping("img");
    canvas.execute(crop(10000), "crop");
    canvas.execute([{ type: "setElementProps", elementId: "img", props: { description: "a" } }], "alt");
    canvas.undo();
    expect([image().crop.left, canvas.state.mode.kind]).toEqual([10000, "crop"]);
  });
});

it("takes back the whole cropping with undo, and leaves it with the next undo", () => {
  const mounted = mount();
  const { canvas, image, editor } = mounted;
  canvas.execute([{ type: "setSlideProps", slideId: "s", props: { notes: "n" } }], "notes");
  canvas.startCropping("img");
  cropABit(mounted);
  canvas.undo();
  expect([canvas.state.mode.kind, image().crop]).toEqual(["crop", CROP]);
  canvas.undo();
  expect([canvas.state.mode.kind, editor.deck.slides[0]!.notes ?? ""]).toEqual(["select", ""]);
});

it("selects the group when the person presses beside the group that they are in", () => {
  const { canvas, press, slide } = mount();
  canvas.select(["child"]);
  press(slide);
  expect(canvas.state.selection).toEqual(["group"]);
  press(slide);
  expect(canvas.state.selection).toEqual([]);
});

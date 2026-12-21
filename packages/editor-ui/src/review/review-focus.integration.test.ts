// @vitest-environment happy-dom

import { afterEach, expect, it, vi } from "vitest";
import { ADDED_CLASS, BEFORE_SIDE, CHANGED_CLASS, ReviewFocus, type ReviewFocusOptions } from "./review-focus.ts";

let focus: ReviewFocus | undefined;
afterEach(() => {
  focus?.dispose();
  focus = undefined;
  document.body.replaceChildren();
});

const size = { width: 960, height: 540 };

const SIDES = [
  { key: BEFORE_SIDE, label: "変更前" },
  { key: "after", label: "変更後" },
];

/** A focus view over two slides. "added" is new, so its before side has no slide. */
function open(overrides: Partial<ReviewFocusOptions> = {}, side = "after") {
  const drawn: HTMLElement[] = [];
  const close = vi.fn(),
    release = vi.fn();
  const panel = document.createElement("section");
  document.body.append(panel);
  const options: ReviewFocusOptions = {
    slides: [
      { id: "first", caption: "スライド 1" },
      { id: "added", caption: "スライド 2（追加）" },
    ],
    sides: SIDES,
    render: (slideId, side) => {
      if (slideId === "added" && side === "before") return { content: "（新しいスライド）", size };
      const slide = document.createElement("div");
      slide.className = "cx-slide";
      slide.dataset.slideId = `${slideId}-${side}`;
      const changed = document.createElement("div");
      changed.className = CHANGED_CLASS;
      slide.append(changed);
      drawn.push(slide);
      return { content: slide, size };
    },
    release,
    close,
    ...overrides,
  };
  focus = new ReviewFocus(panel, options, { slideId: "first", side, zoom: 1, scrollLeft: 0, scrollTop: 0 });
  return { panel, view: focus, options, drawn, close, release };
}

/** Dispatches a key from `target` the way the review does, and returns whether the focus view used it. */
function press(view: ReviewFocus, target: Element, key: string): boolean {
  let used = false;
  document.addEventListener("keydown", (event) => (used = view.keydown(event)), { once: true });
  target.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
  return used;
}

function button(panel: HTMLElement, name: string): HTMLButtonElement {
  const found = [...panel.querySelectorAll("button")].find((b) => (b.getAttribute("aria-label") ?? b.textContent) === name);
  if (!found) throw new Error(`No button: ${name}`);
  return found;
}

it("switches sides in place, moves between slides and returns to the list from the keyboard", () => {
  const { panel, view, drawn, close, release } = open();
  const viewport = panel.querySelector<HTMLElement>(".pg-review-viewport")!;
  expect(viewport.getAttribute("aria-label")).toBe("スライド 1の変更後");
  expect(panel.querySelector(".pg-review-focus-position")!.textContent).toBe("1 / 2");
  expect(button(panel, "前のスライド").disabled).toBe(true);
  // Both sides are drawn, and only the current one is visible.
  expect(panel.querySelector('.pg-review-layer[data-side="after"]')!.hasAttribute("data-active")).toBe(true);
  expect(panel.querySelector('.pg-review-layer[data-side="before"]')!.hasAttribute("data-active")).toBe(false);

  expect(press(view, viewport, " ")).toBe(true);
  expect(view.state.side).toBe("before");
  expect(button(panel, "変更前").getAttribute("aria-pressed")).toBe("true");
  expect(button(panel, "変更後").getAttribute("aria-pressed")).toBe("false");
  expect(panel.querySelector('.pg-review-layer[data-side="before"]')!.hasAttribute("data-active")).toBe(true);
  // Space presses a focused button instead.
  expect(press(view, button(panel, "変更後"), " ")).toBe(false);
  expect(view.state.side).toBe("before");

  expect(press(view, viewport, "ArrowRight")).toBe(true);
  expect(view.state).toMatchObject({ slideId: "added", side: "before", zoom: 1 });
  expect(release.mock.calls.map(([element]) => element)).toEqual(drawn.slice(0, 2));
  expect(panel.querySelector('.pg-review-layer[data-side="before"]')!.textContent).toBe("（新しいスライド）");
  expect(button(panel, "次のスライド").disabled).toBe(true);
  expect(button(panel, "変更箇所へズーム").disabled).toBe(false);
  expect(press(view, viewport, "ArrowRight")).toBe(true);
  expect(view.state.slideId).toBe("added");
  expect(press(view, viewport, "ArrowLeft")).toBe(true);
  expect(view.state.slideId).toBe("first");

  expect(press(view, viewport, "Escape")).toBe(true);
  expect(close).toHaveBeenCalledTimes(1);
  view.dispose();
  focus = undefined;
  expect(panel.querySelector(".pg-review-focus")).toBeNull();
  expect(release).toHaveBeenCalledTimes(5);
});

it("zooms to the changes of a proposal that only adds elements", () => {
  const { panel } = open({
    render: () => {
      const slide = document.createElement("div");
      slide.className = "cx-slide";
      const added = document.createElement("div");
      added.className = ADDED_CLASS;
      slide.append(added);
      return { content: slide, size };
    },
  });
  expect(button(panel, "変更箇所へズーム").disabled).toBe(false);
});

it("zooms in steps, follows the view when fitted and keeps the zoom in its state", () => {
  const { panel, view } = open();
  const viewport = panel.querySelector<HTMLElement>(".pg-review-viewport")!;
  const select = panel.querySelector<HTMLSelectElement>('select[aria-label="表示倍率"]')!;
  const page = panel.querySelector<HTMLElement>(".pg-review-page")!;
  expect(select.value).toBe("1");
  expect(press(view, viewport, "+")).toBe(true);
  expect(view.zoom).toBe(1.5);
  expect(select.value).toBe("1.5");
  expect(page.style.width).toBe("1440px");
  // The outlines of changed elements divide their width by this zoom.
  for (const layer of panel.querySelectorAll<HTMLElement>(".pg-review-layer"))
    expect(layer.style.getPropertyValue("--pg-review-zoom")).toBe("1.5");
  const slide = panel.querySelector<HTMLElement>(".cx-slide")!;
  expect(slide.style.transform).toBe("scale(1.5)");
  // A slide scaled up is drawn at the scale shown, not stretched from a layer at 100%.
  expect(slide.style.willChange).toBe("auto");
  expect(press(view, viewport, "-")).toBe(true);
  expect(press(view, viewport, "-")).toBe(true);
  expect(view.zoom).toBe(0.75);
  expect(slide.style.willChange).toBe("transform");
  expect(press(view, viewport, "0")).toBe(true);
  expect(view.state.zoom).toBe("fit");
  expect(select.value).toBe("fit");
  expect(viewport.hasAttribute("data-fit")).toBe(true);
  expect(press(view, viewport, "1")).toBe(true);
  expect(view.state.zoom).toBe(1);
  expect(viewport.hasAttribute("data-fit")).toBe(false);

  view.setZoom(1.2);
  expect(select.selectedOptions[0]!.textContent).toBe("120%");
  view.setZoom(4);
  expect(button(panel, "拡大").disabled).toBe(true);
  expect(panel.querySelectorAll("select option[data-custom]")).toHaveLength(0);
  select.value = "0.5";
  select.dispatchEvent(new Event("change"));
  expect(view.zoom).toBe(0.5);
  // Keys typed into the zoom menu stay there.
  expect(press(view, select, "1")).toBe(false);
  expect(view.zoom).toBe(0.5);

  const { state } = view;
  view.dispose();
  const restored = new ReviewFocus(
    document.body,
    {
      slides: [{ id: "first", caption: "スライド 1" }],
      sides: SIDES,
      render: () => ({ content: "", size }),
      release() {},
      close() {},
    },
    state,
  );
  expect(restored.state).toMatchObject({ slideId: "first", side: "after", zoom: 0.5 });
  focus = restored;
});

it("shows only the before side of a proposal in conflict, and keeps the after side for the next drawing", () => {
  const { panel, view, options } = open({ sides: SIDES.slice(0, 1) });
  expect(button(panel, "変更前").getAttribute("aria-pressed")).toBe("true");
  expect([...panel.querySelectorAll(".pg-review-sides button")].map((b) => b.textContent)).toEqual(["変更前"]);
  expect(press(view, panel.querySelector(".pg-review-viewport")!, " ")).toBe(true);
  expect(panel.querySelectorAll(".pg-review-layer")).toHaveLength(1);
  // A conflict can last only until the proposal is prepared again, so the review asks for the after side next time.
  expect(view.state.side).toBe("after");
  const { state } = view;
  view.dispose();
  focus = new ReviewFocus(panel, { ...options, sides: SIDES }, state);
  expect(button(panel, "変更後").getAttribute("aria-pressed")).toBe("true");
});

it("cycles through the document and every alternative with one key", () => {
  const sides = [
    { key: BEFORE_SIDE, label: "変更前" },
    { key: "choice:0", label: "案A" },
    { key: "choice:1", label: "案B" },
  ];
  const { panel, view } = open({ sides }, BEFORE_SIDE);
  const viewport = panel.querySelector<HTMLElement>(".pg-review-viewport")!;
  expect([...panel.querySelectorAll(".pg-review-sides button")].map((b) => b.textContent)).toEqual(["変更前", "案A", "案B"]);
  // Each alternative is drawn once, so switching between them keeps the position and the zoom.
  expect(panel.querySelectorAll(".pg-review-layer")).toHaveLength(3);
  for (const side of ["choice:0", "choice:1", BEFORE_SIDE]) {
    expect(press(view, viewport, " ")).toBe(true);
    expect(view.state.side).toBe(side);
    expect(panel.querySelector(`.pg-review-layer[data-side="${side}"]`)!.hasAttribute("data-active")).toBe(true);
  }
  button(panel, "案B").click();
  expect(view.state.side).toBe("choice:1");
  expect(viewport.getAttribute("aria-label")).toBe("スライド 1の案B");
});

it("leaves modified keys to the editor and VS Code", () => {
  const { panel, view } = open();
  const viewport = panel.querySelector(".pg-review-viewport")!;
  let used = true;
  document.addEventListener("keydown", (event) => (used = view.keydown(event)), { once: true });
  viewport.dispatchEvent(new KeyboardEvent("keydown", { key: "+", ctrlKey: true, bubbles: true }));
  expect(used).toBe(false);
  expect(view.zoom).toBe(1);
});

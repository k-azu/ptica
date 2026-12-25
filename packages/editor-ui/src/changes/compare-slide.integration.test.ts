// @vitest-environment happy-dom

import { afterEach, expect, it, vi } from "vitest";
import { CHANGED_CLASS, CompareSlide } from "./compare-slide.ts";

let focus: CompareSlide | undefined;
afterEach(() => {
  focus?.dispose();
  focus = undefined;
  document.body.replaceChildren();
});

const size = { width: 960, height: 540 };

/** The one-slide view over two slides. "added" is new, so the document without the change has no such slide. */
function open() {
  const drawn: HTMLElement[] = [];
  const close = vi.fn(),
    release = vi.fn(),
    shown = vi.fn();
  const panel = document.createElement("section");
  document.body.append(panel);
  const options: ConstructorParameters<typeof CompareSlide>[1] = {
    title: "期限を入れる",
    slides: [
      { id: "first", caption: "スライド1" },
      { id: "added", caption: "スライド2（追加）" },
    ],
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
    shown,
    rows: () => undefined,
    keyListButton: () => document.createElement("button"),
    sides: { before: "変更前", now: "変更後" },
  };
  focus = new CompareSlide(panel, options, { entry: "first", side: "now", zoom: 1, scrollLeft: 0, scrollTop: 0 });
  // The comparison puts the controls in its bar.
  panel.prepend(...focus.heading, focus.sides);
  return { panel, view: focus, options, drawn, close, release, shown };
}

/** Dispatches a key from `target` the way the comparison does, and returns whether the view used it. */
function press(view: CompareSlide, target: Element, key: string): boolean {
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

it("switches sides in place, moves between slides and returns to the cards from the keyboard", () => {
  const { panel, view, drawn, close, release } = open();
  const viewport = panel.querySelector<HTMLElement>(".pg-compare-viewport")!;
  expect(viewport.getAttribute("aria-label")).toBe("スライド1の変更後");
  expect(view.heading.map((node) => node.textContent)).toEqual(["‹ 期限を入れる", "›", "スライド1", "1 / 2‹›"]);
  expect(view.sides.textContent).toBe("変更前変更後");
  expect(panel.querySelector(".pg-compare-footer .pg-slide-position")!.textContent).toBe("スライド1 · 1 / 2");
  expect(button(panel, "前のスライド").disabled).toBe(true);
  // Both sides are drawn, and only the current one is visible.
  expect(panel.querySelector('.pg-compare-layer[data-side="now"]')!.hasAttribute("data-active")).toBe(true);
  expect(panel.querySelector('.pg-compare-layer[data-side="before"]')!.hasAttribute("data-active")).toBe(false);

  expect(press(view, viewport, " ")).toBe(true);
  expect(view.state.side).toBe("before");
  expect(button(panel, "変更前").getAttribute("aria-pressed")).toBe("true");
  expect(button(panel, "変更後").getAttribute("aria-pressed")).toBe("false");
  expect(panel.querySelector('.pg-compare-layer[data-side="before"]')!.hasAttribute("data-active")).toBe(true);
  // Space presses a focused button instead.
  expect(press(view, button(panel, "変更後"), " ")).toBe(false);
  expect(view.state.side).toBe("before");

  expect(press(view, viewport, "ArrowRight")).toBe(true);
  expect(view.state).toMatchObject({ entry: "added", side: "before", zoom: 1 });
  expect(release.mock.calls.map(([element]) => element)).toEqual(drawn.slice(0, 2));
  expect(panel.querySelector('.pg-compare-layer[data-side="before"]')!.textContent).toBe("（新しいスライド）");
  expect(button(panel, "次のスライド").disabled).toBe(true);
  expect(button(panel, "変更箇所へ").disabled).toBe(false);
  expect(press(view, viewport, "ArrowRight")).toBe(true);
  expect(view.state.entry).toBe("added");
  expect(press(view, viewport, "ArrowLeft")).toBe(true);
  expect(view.state.entry).toBe("first");

  expect(press(view, viewport, "Escape")).toBe(true);
  expect(close).toHaveBeenCalledTimes(1);
  view.dispose();
  focus = undefined;
  expect(panel.querySelector(".pg-compare-one")).toBeNull();
  expect(release).toHaveBeenCalledTimes(5);
});

it("zooms in steps, follows the view when fitted and keeps the zoom in its state", () => {
  const { panel, view, options } = open();
  const viewport = panel.querySelector<HTMLElement>(".pg-compare-viewport")!;
  const select = panel.querySelector<HTMLSelectElement>('select[aria-label="表示倍率"]')!;
  const page = panel.querySelector<HTMLElement>(".pg-compare-page")!;
  expect(select.value).toBe("1");
  expect(press(view, viewport, "+")).toBe(true);
  expect(view.state.zoom).toBe(1.5);
  expect(select.value).toBe("1.5");
  expect(page.style.width).toBe("1440px");
  // The outlines of changed elements divide their width by this zoom.
  for (const layer of panel.querySelectorAll<HTMLElement>(".pg-compare-layer"))
    expect(layer.style.getPropertyValue("--pg-compare-zoom")).toBe("1.5");
  const slide = panel.querySelector<HTMLElement>(".cx-slide")!;
  expect(slide.style.transform).toBe("scale(1.5)");
  // A slide scaled up is drawn at the scale shown, not stretched from a layer at 100%.
  expect(slide.style.willChange).toBe("auto");
  expect(press(view, viewport, "-")).toBe(true);
  expect(press(view, viewport, "-")).toBe(true);
  expect(view.state.zoom).toBe(0.75);
  expect(slide.style.willChange).toBe("transform");
  expect(press(view, viewport, "0")).toBe(true);
  expect(view.state.zoom).toBe("fit");
  expect(select.value).toBe("fit");
  expect(viewport.hasAttribute("data-fit")).toBe(true);
  expect(press(view, viewport, "1")).toBe(true);
  expect(view.state.zoom).toBe(1);
  expect(viewport.hasAttribute("data-fit")).toBe(false);
  expect([...select.options].map((option) => option.text)).not.toContain("選んだものに合わせる");
  select.value = "fit-width";
  select.dispatchEvent(new Event("change"));
  expect([view.state.zoom, viewport.dataset.fit]).toEqual(["fit-width", "fit-width"]);

  view.setZoom(1.2);
  expect(select.selectedOptions[0]!.textContent).toBe("120%");
  view.setZoom(4);
  expect(button(panel, "拡大").disabled).toBe(true);
  expect(panel.querySelectorAll("select option[data-custom]")).toHaveLength(0);
  select.value = "0.5";
  select.dispatchEvent(new Event("change"));
  expect(view.state.zoom).toBe(0.5);
  // Keys typed into the zoom menu stay there.
  expect(press(view, select, "1")).toBe(false);
  expect(view.state.zoom).toBe(0.5);

  const { state } = view;
  view.dispose();
  const restored = new CompareSlide(panel, options, state);
  expect(restored.state).toMatchObject({ entry: "first", side: "now", zoom: 0.5 });
  focus = restored;
});

it("leaves modified keys to the editor and VS Code", () => {
  const { panel, view } = open();
  const viewport = panel.querySelector(".pg-compare-viewport")!;
  let used = true;
  document.addEventListener("keydown", (event) => (used = view.keydown(event)), { once: true });
  viewport.dispatchEvent(new KeyboardEvent("keydown", { key: "+", ctrlKey: true, bubbles: true }));
  expect(used).toBe(false);
  expect(view.state.zoom).toBe(1);
});

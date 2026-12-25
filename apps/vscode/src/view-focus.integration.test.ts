// @vitest-environment happy-dom
import { beforeEach, expect, it, vi } from "vitest";
import { focusOnlyInUse, takeFocusOfTab } from "./view-focus.ts";

const inUse = vi.spyOn(document, "hasFocus").mockReturnValue(true);
const slide = document.createElement("div");
slide.tabIndex = 0;
focusOnlyInUse(window, () => slide.focus());

const focused = () => document.activeElement;
/** Chromium takes the focus from the control and then from the page. */
function leave(): void {
  (focused() as HTMLElement).blur();
  inUse.mockReturnValue(false);
  window.dispatchEvent(new Event("blur"));
}
function comeBack(): void {
  inUse.mockReturnValue(true);
  window.dispatchEvent(new Event("focus"));
}
let a: HTMLButtonElement, b: HTMLButtonElement;
beforeEach(async () => {
  document.body.innerHTML = "<button>a</button><button>b</button>";
  document.body.append(slide);
  [a, b] = document.querySelectorAll("button") as unknown as [HTMLButtonElement, HTMLButtonElement];
  inUse.mockReturnValue(true);
  a.focus();
});

it("gives the focus to a control that is drawn again only while the person is in the view, and else when they come back", () => {
  expect(focused()).toBe(a);
  leave();
  // Drawn again while the person types somewhere else.
  a.focus();
  b.focus();
  expect(focused()).toBe(document.body);
  comeBack();
  expect(focused()).toBe(b);

  // The person comes back by a press, which is handled before the page has the focus.
  leave();
  a.addEventListener("pointerdown", () => a.focus());
  a.dispatchEvent(new Event("pointerdown", { bubbles: true }));
  comeBack();
  expect(focused()).toBe(a);
  a.dispatchEvent(new Event("pointerup", { bubbles: true }));
});

it("gives the focus back to the control that the person left, or to the slide without one", async () => {
  leave();
  comeBack();
  expect(focused()).toBe(a);

  // The control is gone when they come back.
  leave();
  a.remove();
  comeBack();
  expect(focused()).toBe(slide);

  // No control had the focus when they left.
  b.focus();
  b.blur();
  await new Promise((resolve) => setTimeout(resolve, 0));
  inUse.mockReturnValue(false);
  window.dispatchEvent(new Event("blur"));
  comeBack();
  expect(focused()).toBe(slide);
});

it("takes the focus when only the frame of VS Code around the view has it", async () => {
  const focus = vi.spyOn(window, "focus").mockImplementation(comeBack);
  const frame = Object.assign(new EventTarget(), { document: { hasFocus: () => true } });
  takeFocusOfTab(window);
  leave();
  window.dispatchEvent(new MessageEvent("message", { source: window }));
  expect(focus).not.toHaveBeenCalled();
  window.dispatchEvent(new MessageEvent("message", { source: frame as unknown as Window }));
  expect(focused()).toBe(a);

  // The person left the tab and came back.
  leave();
  frame.dispatchEvent(new Event("focus"));
  await vi.waitFor(() => expect(focused()).toBe(a));
  expect(focus).toHaveBeenCalledTimes(2);

  // The view has the focus already.
  frame.dispatchEvent(new Event("focus"));
  await new Promise((resolve) => setTimeout(resolve, 5));
  expect(focus).toHaveBeenCalledTimes(2);
});

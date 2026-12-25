// @vitest-environment happy-dom
import { expect, it, vi } from "vitest";
import { focusOnlyInUse } from "./view-focus.ts";

it("gives the focus to a control only while the person is in the view, and else when they come back", () => {
  document.body.innerHTML = "<button>a</button><button>b</button>";
  const [a, b] = document.querySelectorAll("button");
  const inUse = vi.spyOn(document, "hasFocus").mockReturnValue(true);
  focusOnlyInUse(window);
  a!.focus();
  expect(document.activeElement).toBe(a);

  // Drawn again while the person types somewhere else.
  a!.blur();
  inUse.mockReturnValue(false);
  a!.focus();
  b!.focus();
  expect(document.activeElement).toBe(document.body);
  inUse.mockReturnValue(true);
  window.dispatchEvent(new Event("focus"));
  expect(document.activeElement).toBe(b);

  // The person comes back by a press, which is handled before the page has the focus.
  b!.blur();
  inUse.mockReturnValue(false);
  b!.focus();
  a!.addEventListener("pointerdown", () => a!.focus());
  a!.dispatchEvent(new Event("pointerdown", { bubbles: true }));
  inUse.mockReturnValue(true);
  window.dispatchEvent(new Event("focus"));
  expect(document.activeElement).toBe(a);
});

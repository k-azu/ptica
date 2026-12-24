/**
 * Leaves the keyboard where the person works. The editor gives the focus back to a control that it drew again, and in a
 * view that the person is not in, that would take the keyboard from another view of the document, or from the chat with an
 * agent whose edit the view just drew. The control gets the focus when the person comes back.
 */
export function focusOnlyInUse(window: Window & typeof globalThis): void {
  const { document } = window;
  let waiting: { element: HTMLElement | SVGElement; options: FocusOptions | undefined } | undefined;
  // The press with which the person comes back is handled before the page has the focus, which the editor takes then.
  let pressed = false;
  const press = ({ type }: Event) => {
    pressed = type === "pointerdown";
  };
  for (const type of ["pointerdown", "pointerup", "pointercancel"]) window.addEventListener(type, press, true);
  for (const { prototype } of [window.HTMLElement, window.SVGElement]) {
    const { focus } = prototype;
    prototype.focus = function (this: HTMLElement | SVGElement, options?: FocusOptions) {
      if (pressed || document.hasFocus()) focus.call(this, options);
      else waiting = { element: this, options };
    };
  }
  window.addEventListener("focus", () => {
    const next = waiting;
    waiting = undefined;
    if (next?.element.isConnected && document.activeElement === document.body) next.element.focus(next.options);
  });
}

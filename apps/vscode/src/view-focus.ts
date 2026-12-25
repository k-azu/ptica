type Focusable = HTMLElement | SVGElement;

/**
 * Leaves the keyboard where the person works. The editor gives the focus back to a control that it drew again, and in a
 * view that the person is not in, that would take the keyboard from another view of the document, or from the chat with an
 * agent whose edit the view just drew. The control gets the focus when the person comes back.
 *
 * So does the control that they left, since Chromium takes the focus from it when they go to another part of VS Code.
 * Without either, `take` gives the keyboard to the slide. A press says itself where the keyboard goes.
 */
export function focusOnlyInUse(window: Window & typeof globalThis, take: () => void): void {
  const { document } = window;
  let waiting: { element: Focusable; options?: FocusOptions | undefined } | undefined;
  // The press with which the person comes back is handled before the page has the focus, which the editor takes then.
  let pressed = false;
  const press = ({ type }: Event) => {
    pressed = type === "pointerdown";
  };
  for (const type of ["pointerdown", "pointerup", "pointercancel"]) window.addEventListener(type, press, true);
  for (const { prototype } of [window.HTMLElement, window.SVGElement]) {
    const { focus } = prototype;
    prototype.focus = function (this: Focusable, options?: FocusOptions) {
      if (pressed || document.hasFocus()) focus.call(this, options);
      else waiting = { element: this, options };
    };
  }
  // The control and the page lose the focus in one task when the person leaves the view.
  let lost: Focusable | undefined;
  window.addEventListener("focusout", ({ target }) => {
    lost = target as Focusable;
    window.setTimeout(() => {
      lost = undefined;
    }, 0);
  });
  window.addEventListener("blur", () => {
    waiting = lost && { element: lost, options: { preventScroll: true } };
  });
  window.addEventListener("focus", () => {
    const next = waiting;
    waiting = undefined;
    if (pressed || document.activeElement !== document.body) return;
    next?.element.focus(next.options);
    if (document.activeElement === document.body) take();
  });
}

/**
 * Takes the keyboard as soon as VS Code gives it to the tab. VS Code shows the view in a frame of its own. It focuses that
 * frame, and tells it 50 ms later to focus the view. It leaves that out when it hears in between that the frame lost the
 * focus, which it does up to 250 ms late, so also when the person left the tab and came back at once. The keys would then
 * go to neither.
 */
export function takeFocusOfTab(window: Window & typeof globalThis): void {
  // VS Code hides the frame from the view. The messages of the extension come from it.
  const meet = ({ source }: MessageEvent) => {
    if (!source || source === window) return;
    window.removeEventListener("message", meet);
    const frame = source as Window;
    const pass = () => {
      if (frame.document.hasFocus() && !window.document.hasFocus()) window.focus();
    };
    // Chromium moves the focus to no other frame while it tells of the last move.
    frame.addEventListener("focus", () => window.setTimeout(pass, 0));
    pass();
  };
  window.addEventListener("message", meet);
}

/** How far a finger may slip while it presses, in CSS px. */
const SLIP = 8;
const HOLD_MS = 500;
/** For how long after a finger the browser can send mouse events that stand for it. */
const ECHO_MS = 700;

/**
 * Asks for the menu of what a finger stays on, as a right click does. Not every browser does so. A finger that opened a
 * menu neither presses nor drags anything after that.
 */
export function menuOnHold(host: HTMLElement): void {
  const doc = host.ownerDocument;
  let press = new AbortController();
  host.addEventListener(
    "pointerdown",
    (start) => {
      press.abort();
      if (start.pointerType !== "touch" || !start.isPrimary) return;
      press = new AbortController();
      const current = press;
      const view = doc.defaultView!;
      const listen = (types: readonly string[], run: (event: Event) => void) => {
        for (const type of types) doc.addEventListener(type, run, { capture: true, signal: current.signal });
      };
      let opened = false;
      const timer = view.setTimeout(() => {
        const { target, clientX, clientY } = start;
        opened = !target!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, button: 2, clientX, clientY }));
      }, HOLD_MS);
      const stop = () => view.clearTimeout(timer);
      current.signal.addEventListener("abort", stop);
      listen(["pointerdown"], () => current.abort());
      listen(["pointermove"], (event) => {
        const { clientX, clientY } = event as PointerEvent;
        if (Math.hypot(clientX - start.clientX, clientY - start.clientY) >= SLIP) stop();
      });
      listen(["pointerup", "pointercancel"], () => {
        stop();
        view.setTimeout(() => current.abort(), ECHO_MS);
      });
      listen(["dragstart", "contextmenu", "mousedown", "mouseup", "click"], (event) => {
        // The browser can tell of a long press before the timer does.
        stop();
        if (event.type !== "dragstart" && !opened) return;
        event.preventDefault();
        event.stopImmediatePropagation();
      });
    },
    true,
  );
}

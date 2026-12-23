/** How often to look whether the person has finished. */
const INTERVAL_MS = 30;

/**
 * Waits until the person neither composes text nor drags, so that a write that is not theirs, such as an agent's, does
 * not cut their input short. `busy` tells whether they do, as `personBusy` of the canvas and of the standard editor.
 * `settle` waits for what they have finished to reach the document, in a host that keeps it elsewhere. Returns false
 * when they stay busy longer than `timeoutMs`, 5 seconds unless given, so that the writer can try again later.
 */
export async function whenPersonIdle({
  busy,
  settle = async () => {},
  timeoutMs = 5000,
}: {
  busy: () => boolean;
  settle?: () => Promise<unknown>;
  timeoutMs?: number;
}): Promise<boolean> {
  const deadline = performance.now() + timeoutMs;
  await settle();
  while (busy()) {
    if (performance.now() > deadline) return false;
    await new Promise((resolve) => setTimeout(resolve, INTERVAL_MS));
    await settle();
  }
  return true;
}

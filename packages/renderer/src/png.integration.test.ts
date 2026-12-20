import { afterEach, expect, it, vi } from "vitest";
import { encodePng } from "./png.ts";

function canvas(mode: "success" | "error" | "failure" | "timeout" | "unavailable") {
  const close = vi.fn(),
    terminate = vi.fn(),
    revokeObjectURL = vi.fn();
  const toBlob = vi.fn((done: (value: Blob) => void) => done(new Blob([new Uint8Array([1, 2, 3])])));
  class Worker {
    onmessage?: (event: { data: ArrayBuffer | null }) => void;
    onerror?: (event: { preventDefault: () => void }) => void;
    terminate = terminate;
    postMessage() {
      if (mode === "timeout") return;
      queueMicrotask(() => {
        if (mode === "error") this.onerror?.({ preventDefault: () => {} });
        else this.onmessage?.({ data: mode === "failure" ? null : new Uint8Array([4, 5, 6]).buffer });
      });
    }
  }
  const element = {
    ownerDocument: {
      defaultView: {
        Worker: mode === "unavailable" ? undefined : Worker,
        OffscreenCanvas: class {},
        createImageBitmap: async () => ({ close }),
        URL: { createObjectURL: () => "blob:png", revokeObjectURL },
        setTimeout,
        clearTimeout,
      },
    },
    toBlob,
  } as unknown as HTMLCanvasElement;
  return { element, close, terminate, revokeObjectURL, toBlob };
}
afterEach(() => vi.useRealTimers());

it("Workerの結果を返し、画素・Worker・URLを解放する", async () => {
  const c = canvas("success");
  expect(await encodePng(c.element)).toEqual(new Uint8Array([4, 5, 6]));
  expect(c.toBlob).not.toHaveBeenCalled();
  expect(c.close).toHaveBeenCalledOnce();
  expect(c.terminate).toHaveBeenCalledOnce();
  expect(c.revokeObjectURL).toHaveBeenCalledWith("blob:png");
});

it.each([
  { mode: "error", when: "cannot start" },
  { mode: "failure", when: "cannot encode the PNG" },
  { mode: "unavailable", when: "is unavailable" },
] as const)("encodes with canvas.toBlob when the Worker $when", async ({ mode }) => {
  const c = canvas(mode);
  expect(await encodePng(c.element)).toEqual(new Uint8Array([1, 2, 3]));
  expect(c.toBlob).toHaveBeenCalledOnce();
  if (mode !== "unavailable") {
    expect(c.terminate).toHaveBeenCalledOnce();
    expect(c.revokeObjectURL).toHaveBeenCalledOnce();
  }
});

it("応答しないWorkerを終了して代替処理へ進む", async () => {
  vi.useFakeTimers();
  const c = canvas("timeout");
  const result = encodePng(c.element);
  await vi.advanceTimersByTimeAsync(5000);
  expect(await result).toEqual(new Uint8Array([1, 2, 3]));
  expect(c.terminate).toHaveBeenCalledOnce();
  expect(c.close).toHaveBeenCalledOnce();
  expect(c.revokeObjectURL).toHaveBeenCalledOnce();
});

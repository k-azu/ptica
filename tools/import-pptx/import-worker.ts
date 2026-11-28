import type { Slide } from "../../packages/extension-office/src/model.ts";
import { type ImportResult, importPptx } from "../../packages/extension-office/src/pptx.ts";

export type ImportWorkerMessage =
  | { type: "start"; result: ImportResult }
  | { type: "slides"; slides: Slide[] }
  | { type: "complete"; convertMs: number }
  | { type: "error"; error: string };

const scope = globalThis as unknown as {
  onmessage: (event: MessageEvent<Uint8Array>) => void;
  postMessage: (data: ImportWorkerMessage, transfer?: Transferable[]) => void;
};
scope.onmessage = (event) => {
  try {
    const start = performance.now(),
      result = importPptx(event.data),
      convertMs = performance.now() - start;
    scope.postMessage(
      { type: "start", result: { ...result, deck: { ...result.deck, slides: [] } } },
      Object.values(result.images).map((bytes) => bytes.buffer as ArrayBuffer),
    );
    // 受信側のstructured cloneもスライド数に比例して長い1タスクにしない。
    for (let i = 0; i < result.deck.slides.length; i += 4)
      scope.postMessage({ type: "slides", slides: result.deck.slides.slice(i, i + 4) });
    scope.postMessage({ type: "complete", convertMs });
  } catch (error) {
    scope.postMessage({ type: "error", error: String(error) });
  }
};

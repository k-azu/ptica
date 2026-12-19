import type { ImportResult } from "@ptica/ooxml";
import type { Slide } from "../../packages/extension-office/src/model.ts";
import { importPptx } from "../fixtures/office-sdk.ts";

export type ImportWorkerMessage =
  | { type: "start"; result: ImportResult }
  | { type: "slides"; slides: Slide[] }
  | { type: "complete" }
  | { type: "error"; error: string };

const scope = globalThis as unknown as {
  onmessage: (event: MessageEvent<Uint8Array>) => void;
  postMessage: (data: ImportWorkerMessage, transfer?: Transferable[]) => void;
};
scope.onmessage = (event) => {
  try {
    const result = importPptx(event.data);
    scope.postMessage(
      { type: "start", result: { ...result, deck: { ...result.deck, slides: [] } } },
      Object.values(result.images).map((bytes) => bytes.buffer as ArrayBuffer),
    );
    // 受信側のstructured cloneもスライド数に比例して長い1タスクにしない。
    for (let i = 0; i < result.deck.slides.length; i += 4)
      scope.postMessage({ type: "slides", slides: result.deck.slides.slice(i, i + 4) });
    scope.postMessage({ type: "complete" });
  } catch (error) {
    scope.postMessage({ type: "error", error: String(error) });
  }
};

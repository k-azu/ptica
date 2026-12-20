import { OperationError } from "@ptica/core/app-api";

// Workerのコードは外部の変数を参照せず、転送された画素だけを扱う。
const workerSource = `onmessage = async ({ data: bitmap }) => {
  try {
    const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
    const context = canvas.getContext("2d");
    if (context) {
      context.drawImage(bitmap, 0, 0);
      const blob = await canvas.convertToBlob({ type: "image/png" });
      const buffer = await blob.arrayBuffer();
      postMessage(buffer, [buffer]);
    } else postMessage(null);
  } catch {
    postMessage(null);
  } finally {
    bitmap.close();
  }
};`;

/**
 * Encodes a canvas as PNG in a Worker. canvas.toBlob waits for the main thread to go idle, and a VS Code webview
 * gives it none, so each image waits a second there.
 */
export async function encodePng(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  const win = canvas.ownerDocument.defaultView;
  if (win?.Worker && win.OffscreenCanvas && win.createImageBitmap) {
    let worker: Worker | undefined, url: string | undefined, bitmap: ImageBitmap | undefined, timeout: number | undefined;
    try {
      url = win.URL.createObjectURL(new Blob([workerSource], { type: "text/javascript" }));
      worker = new win.Worker(url);
      const activeWorker = worker;
      // Listen before the pixels are ready, so that a start failure, such as one that a CSP causes, is not missed. Each
      // failure resolves undefined and falls back to canvas.toBlob.
      const output = new Promise<ArrayBuffer | undefined>((resolve) => {
        timeout = win.setTimeout(() => resolve(undefined), 5000);
        activeWorker.onmessage = (event: MessageEvent<ArrayBuffer | null>) => resolve(event.data ?? undefined);
        activeWorker.onerror = (event) => {
          event.preventDefault();
          resolve(undefined);
        };
        activeWorker.onmessageerror = () => resolve(undefined);
      });
      bitmap = await win.createImageBitmap(canvas);
      activeWorker.postMessage(bitmap, [bitmap]);
      const buffer = await output;
      if (buffer) return new Uint8Array(buffer);
    } catch {
      // Worker非対応やCSPによる禁止でも、従来のホストで画像出力を続けられる。
    } finally {
      if (timeout !== undefined) win.clearTimeout(timeout);
      bitmap?.close();
      worker?.terminate();
      if (url) win.URL.revokeObjectURL(url);
    }
  }
  const blob = await new Promise<Blob>((resolve, reject) =>
    canvas.toBlob((value) => (value ? resolve(value) : reject(new OperationError("render-failed", "Cannot export the PNG."))), "image/png"),
  );
  return new Uint8Array(await blob.arrayBuffer());
}

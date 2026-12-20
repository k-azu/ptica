import { OperationError } from "@ptica/core/app-api";

// Workerのコードは外部の変数を参照せず、転送された画素だけを扱う。
const workerSource = `onmessage = async ({ data: bitmap }) => {
  try {
    const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
    const context = canvas.getContext("2d");
    if (!context) throw new Error("Cannot create a canvas for PNG export.");
    context.drawImage(bitmap, 0, 0);
    const blob = await canvas.convertToBlob({ type: "image/png" });
    const buffer = await blob.arrayBuffer();
    postMessage(buffer, [buffer]);
  } catch (error) {
    postMessage({ error: String(error) });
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
      // CSPなどによる起動エラーを、画素の準備中も取りこぼさない。
      const output = new Promise<ArrayBuffer>((resolve, reject) => {
        timeout = win.setTimeout(() => reject(new Error("The PNG export worker did not respond.")), 5000);
        activeWorker.onmessage = (event: MessageEvent<ArrayBuffer | { error: string }>) => {
          if ("error" in event.data) reject(new Error(event.data.error));
          else resolve(event.data);
        };
        activeWorker.onerror = (event) => {
          event.preventDefault();
          reject(new Error("Cannot start the PNG export worker."));
        };
        activeWorker.onmessageerror = () => reject(new Error("Cannot read the PNG export worker response."));
      });
      void output.catch(() => {});
      bitmap = await win.createImageBitmap(canvas);
      activeWorker.postMessage(bitmap, [bitmap]);
      return new Uint8Array(await output);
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

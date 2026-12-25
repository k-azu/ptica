import type { ImageAsset } from "@ptica/core/app-api";

export function imageDataUrl(mimeType: string, bytes: Uint8Array): string {
  const chunks: string[] = [];
  for (let at = 0; at < bytes.length; at += 8192) chunks.push(String.fromCharCode(...bytes.subarray(at, at + 8192)));
  return `data:${mimeType};base64,${btoa(chunks.join(""))}`;
}

/** The URLs of images on the screen, made once for each image: blob: URLs, and data: URLs for what SVG images embed. */
export class ImageUrls {
  readonly #shown = new Map<string, string>();
  readonly #embedded = new Map<string, string>();

  get({ id, mimeType }: ImageAsset, bytes: Uint8Array, embedded = false): string {
    const urls = embedded ? this.#embedded : this.#shown;
    const url =
      urls.get(id) ??
      (embedded ? imageDataUrl(mimeType, bytes) : URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: mimeType })));
    urls.set(id, url);
    return url;
  }

  release(id: string): void {
    const url = this.#shown.get(id);
    if (url !== undefined) URL.revokeObjectURL(url);
    this.#shown.delete(id);
    this.#embedded.delete(id);
  }

  dispose(): void {
    for (const id of [...this.#shown.keys(), ...this.#embedded.keys()]) this.release(id);
  }
}

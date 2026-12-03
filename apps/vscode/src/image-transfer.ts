/** 同じWebviewへ送った不変の画像バイト列は、文書の版が変わっても再送しない。 */
export class ImageTransfer {
  readonly #sent = new Map<string, Uint8Array>();
  forget(id: string): void {
    this.#sent.delete(id);
  }
  take(images: Record<string, Uint8Array>, reset = false): Record<string, number[]> {
    if (reset) this.#sent.clear();
    const result: Record<string, number[]> = Object.create(null);
    for (const [id, data] of Object.entries(images)) {
      if (this.#sent.get(id) === data) continue;
      result[id] = Array.from(data);
      this.#sent.set(id, data);
    }
    return result;
  }
}

/**
 * Whether received images give a known image other bytes. The editor view keeps what it made from the bytes of each
 * image, so it has to take in the whole document again. New images, such as the fallback image of a chart after an edit,
 * and images sent again unchanged can be added while a change is applied.
 */
export function replacesImages(known: Readonly<Record<string, Uint8Array>>, images: Readonly<Record<string, readonly number[]>>): boolean {
  return Object.entries(images).some(([id, data]) => {
    const old = Object.hasOwn(known, id) ? known[id] : undefined;
    return !!old && (old.length !== data.length || old.some((byte, i) => byte !== data[i]));
  });
}

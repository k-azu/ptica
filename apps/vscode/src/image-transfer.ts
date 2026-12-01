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

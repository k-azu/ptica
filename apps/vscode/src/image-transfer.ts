const sameBytes = (a: Uint8Array, b: Uint8Array) =>
  a.length === b.length && Buffer.from(a.buffer, a.byteOffset, a.length).equals(Buffer.from(b.buffer, b.byteOffset, b.length));

/** Sends each image to one webview once, and again only when its bytes change, whatever version of the document holds it. */
export class ImageTransfer {
  readonly #sent = new Map<string, Uint8Array>();
  forget(id: string): void {
    this.#sent.delete(id);
  }
  /** Records images that the view already holds, such as those it just uploaded in an edit. */
  remember(images: Readonly<Record<string, Uint8Array>>): void {
    for (const [id, data] of Object.entries(images)) this.#sent.set(id, data);
  }
  take(images: Record<string, Uint8Array>, reset = false): Record<string, Uint8Array> {
    if (reset) this.#sent.clear();
    const result: Record<string, Uint8Array> = Object.create(null);
    for (const [id, data] of Object.entries(images)) {
      const sent = this.#sent.get(id);
      // A file read again, such as after a change on disk, gives new arrays with the same images, which the view has.
      if (sent === data || (sent && sameBytes(sent, data))) {
        this.#sent.set(id, data);
        continue;
      }
      result[id] = data;
      this.#sent.set(id, data);
    }
    return result;
  }
}

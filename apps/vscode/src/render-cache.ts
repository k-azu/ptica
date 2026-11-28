/** 最後の描画1件だけを保持し、同時要求も共有する。失敗は再試行できる。 */
export class RenderCache<T> {
  #entry: { key: string; result: Promise<T> } | undefined;
  get(key: string, render: () => Promise<T>): Promise<T> {
    if (this.#entry?.key === key) return this.#entry.result;
    const result = Promise.resolve().then(render);
    this.#entry = { key, result };
    void result.catch(() => {
      if (this.#entry?.result === result) this.#entry = undefined;
    });
    return result;
  }
  clear(): void {
    this.#entry = undefined;
  }
}

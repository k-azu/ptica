/**
 * Reads a file that changed on disk once it has not changed for a moment, since another program may write it in several
 * steps. A read that is put off, such as during IME composition in the view, runs again later, and a read that fails runs
 * once more before the failure is reported. A change during a read schedules the next read, which takes the place of the
 * later one of the read before it.
 */
export class FileChangeReader {
  readonly #read: () => Promise<boolean>;
  readonly #failed: (error: unknown) => void;
  readonly #settleMs: number;
  readonly #laterMs: number;
  #timer: ReturnType<typeof setTimeout> | undefined;
  #changes = 0;
  #disposed = false;

  /** `read` returns false when the read is put off. */
  constructor(read: () => Promise<boolean>, failed: (error: unknown) => void, settleMs = 300, laterMs = 1000) {
    this.#read = read;
    this.#failed = failed;
    this.#settleMs = settleMs;
    this.#laterMs = laterMs;
  }

  changed(): void {
    if (this.#disposed) return;
    this.#changes++;
    this.#schedule(true, this.#settleMs);
  }

  dispose(): void {
    this.#disposed = true;
    clearTimeout(this.#timer);
  }

  #schedule(retry: boolean, delay: number): void {
    clearTimeout(this.#timer);
    this.#timer = setTimeout(() => void this.#run(retry), delay);
  }

  async #run(retry: boolean): Promise<void> {
    if (this.#disposed) return;
    const changes = this.#changes;
    try {
      if (await this.#read()) return;
      if (!this.#disposed && changes === this.#changes) this.#schedule(retry, this.#laterMs);
    } catch (error) {
      // A change during the read has scheduled a read that reports its own failure.
      if (this.#disposed || changes !== this.#changes) return;
      if (retry) this.#schedule(false, this.#laterMs);
      else this.#failed(error);
    }
  }
}

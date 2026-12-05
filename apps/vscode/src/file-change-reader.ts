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

/**
 * The patterns that watch the file of a document and, for a .ptica.json document, its images folder, with the folder of
 * the pattern relative to the folder of the document.
 *
 * On Windows, a watcher keeps the folder it watches open, and a folder cannot be renamed while a folder below it is open.
 * VS Code watches a pattern with a path segment recursively and serves it from its own watcher of the workspace folders on
 * disk, which keeps no other folder open. So a document in a workspace folder has one pattern with the images folder in
 * it, also a .ptica document, whose watcher ignores that folder. Outside a workspace, the patterns have no path segment,
 * so that the watchers do not watch the folders below the document, which may be large.
 */
export function watchPatterns(inWorkspace: boolean, images: boolean): { folder: "" | "assets"; pattern: string }[] {
  if (inWorkspace) return [{ folder: "", pattern: "{*,assets/*}" }];
  return [{ folder: "", pattern: "*" }, ...(images ? [{ folder: "assets" as const, pattern: "*" }] : [])];
}

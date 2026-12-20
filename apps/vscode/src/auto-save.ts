export interface AutoSaveHost {
  /** 無効、または標準の自動保存に任せる場合はundefined。 */
  delay(): number | undefined;
  dirty(): boolean;
  prepare(): Promise<boolean>;
  save(): Promise<boolean>;
  error(error: unknown): void;
}

export function autoSaveDelay(mode: unknown, delay: unknown, nativeMode: unknown): number | undefined {
  if (mode !== "afterDelay" || nativeMode === "afterDelay") return undefined;
  return typeof delay === "number" && Number.isInteger(delay) && delay >= 100 && delay <= 60000 ? delay : 1000;
}

/** 文書ごとに入力をまとめ、保存中の更新とIMEによる延期を次の保存へつなぐ。 */
export class DocumentAutoSave {
  readonly #host: AutoSaveHost;
  #timer: ReturnType<typeof setTimeout> | undefined;
  #revision = 0;
  #running = false;
  #disposed = false;
  #reported = false;

  constructor(host: AutoSaveHost) {
    this.#host = host;
  }

  changed(): void {
    this.#revision++;
    this.#schedule();
  }

  dispose(): void {
    this.#disposed = true;
    clearTimeout(this.#timer);
    this.#timer = undefined;
  }

  #schedule(): void {
    clearTimeout(this.#timer);
    this.#timer = undefined;
    // TextDocumentの変更通知時点ではisDirtyの更新がまだ届いていない場合がある。
    if (this.#disposed || this.#running) return;
    const delay = this.#host.delay();
    if (delay === undefined) return;
    this.#timer = setTimeout(() => void this.#run(), delay);
  }

  async #run(): Promise<void> {
    this.#timer = undefined;
    if (this.#disposed || !this.#host.dirty() || this.#host.delay() === undefined) return;
    this.#running = true;
    const revision = this.#revision;
    let retry = false;
    try {
      if (!(await this.#host.prepare())) {
        retry = true;
        return;
      }
      // 入力の同期中に設定変更・終了・新しい編集があれば、古い予約では保存しない。
      if (this.#disposed || revision !== this.#revision || !this.#host.dirty() || this.#host.delay() === undefined) return;
      if (!(await this.#host.save())) throw new Error("Could not save the document.");
      this.#reported = false;
    } catch (error) {
      if (!this.#disposed && !this.#reported) {
        this.#reported = true;
        this.#host.error(error);
      }
      // 失敗だけでは再試行せず、次の編集・設定変更または手動保存を待つ。
    } finally {
      this.#running = false;
      if (retry || revision !== this.#revision) this.#schedule();
    }
  }
}

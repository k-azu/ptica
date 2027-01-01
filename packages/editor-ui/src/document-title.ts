import { icon } from "./editor-shell.ts";

/** 文書の編集履歴とは独立した、ホストのファイル名の入力。 */
export class DocumentTitle {
  readonly element: HTMLElement;
  readonly button: HTMLButtonElement;
  readonly input: HTMLInputElement;
  readonly error: HTMLElement;
  readonly #measure: HTMLElement;
  readonly #indicator: HTMLElement;
  readonly #status: HTMLElement;
  readonly #doc: Document;
  // oxlint-disable-next-line typescript/no-invalid-void-type -- a host's function may finish without a value.
  readonly #rename: ((name: string) => Promise<string | void>) | undefined;
  /** The text for a name that the host could not use. */
  readonly #failed: (error: unknown) => string;
  #title: string;
  #revision = 0;
  #pending: string | undefined;
  #editing = false;
  #composing = false;
  #pointerDown = false;
  #blurPending = false;
  #timer: number | undefined;
  #disposed = false;
  constructor(
    doc: Document,
    title: string,
    // oxlint-disable-next-line typescript/no-invalid-void-type -- a host's function may finish without a value.
    rename: ((name: string) => Promise<string | void>) | undefined,
    failed: (error: unknown) => string,
  ) {
    this.#doc = doc;
    this.#rename = rename;
    this.#failed = failed;
    this.#title = title;
    this.element = doc.createElement("div");
    this.element.className = "pg-document-title";
    this.#measure = doc.createElement("span");
    this.#measure.className = "pg-title-size";
    this.#measure.setAttribute("aria-hidden", "true");
    this.button = doc.createElement("button");
    this.button.type = "button";
    this.button.disabled = !rename;
    this.button.setAttribute("aria-label", "文書名を変更");
    this.input = doc.createElement("input");
    this.input.className = "pg-title-input";
    this.input.setAttribute("aria-label", "文書名（拡張子を除く）");
    this.input.hidden = true;
    this.#indicator = doc.createElement("span");
    this.#indicator.className = "pg-title-indicator";
    this.#indicator.setAttribute("aria-hidden", "true");
    if (rename) this.#indicator.append(icon(doc, "edit"));
    this.#status = doc.createElement("span");
    this.#status.className = "pg-title-status";
    this.#status.setAttribute("role", "status");
    this.error = doc.createElement("span");
    this.error.className = "pg-title-error";
    this.error.id = `pg-title-error-${crypto.randomUUID()}`;
    this.error.setAttribute("role", "alert");
    this.error.hidden = true;
    this.input.setAttribute("aria-describedby", this.error.id);
    this.element.append(this.#measure, this.button, this.input, this.#indicator, this.#status, this.error);
    this.setTitle(title);
    this.button.onclick = () => {
      if (this.#pending || this.#disposed) return;
      this.#clearError();
      this.#freezeWidth();
      this.input.value = this.#title;
      this.#editing = true;
      this.button.hidden = true;
      this.input.hidden = false;
      this.input.focus();
      this.input.select();
    };
    this.input.oninput = () => {
      this.#clearError();
      this.#measure.textContent = this.input.value || " ";
      this.#freezeWidth();
    };
    this.input.addEventListener("compositionstart", () => {
      this.#composing = true;
    });
    this.input.addEventListener("compositionend", () => {
      this.#composing = false;
      if (this.#blurPending) this.#scheduleBlur();
    });
    this.input.onkeydown = (event) => {
      if (this.#composing || event.isComposing || event.keyCode === 229) return;
      if (event.key !== "Escape" && event.key !== "Enter") return;
      event.preventDefault();
      event.stopPropagation();
      if (this.#pending) return;
      if (event.key === "Escape") {
        this.#clearError();
        this.#close(true);
      } else void this.#commit(true);
    };
    this.input.onfocus = () => {
      this.#blurPending = false;
    };
    this.input.onblur = () => {
      if (!this.#editing || this.#pending) return;
      this.#blurPending = true;
      this.#scheduleBlur();
    };
    doc.addEventListener("pointerdown", this.#onPointerDown, true);
    doc.addEventListener("pointerup", this.#onPointerUp, true);
    doc.addEventListener("pointercancel", this.#onPointerUp, true);
  }
  #onPointerDown = (): void => {
    this.#pointerDown = this.#editing;
  };
  #onPointerUp = (): void => {
    this.#pointerDown = false;
    if (this.#blurPending) this.#scheduleBlur();
  };
  #scheduleBlur(): void {
    if (this.#composing || this.#pointerDown || this.#timer !== undefined || this.#disposed) return;
    // blurはpointerdownで起きる。移動先のclickとIMEの最後のinputを処理してから改名する。
    this.#timer = this.#doc.defaultView!.setTimeout(() => {
      this.#timer = undefined;
      if (this.#blurPending && !this.#composing && !this.#pointerDown && this.#doc.activeElement !== this.input) {
        this.#blurPending = false;
        void this.#commit(false);
      }
    }, 0);
  }
  #freezeWidth(): void {
    const width = this.element.getBoundingClientRect().width;
    if (width > 0) this.element.style.setProperty("--pg-title-floor", `${Math.max(width, this.#measure.scrollWidth + 2)}px`);
  }
  #showError(message: string): void {
    this.error.textContent = message;
    this.error.hidden = false;
    this.input.setAttribute("aria-invalid", "true");
  }
  #clearError(): void {
    this.error.hidden = true;
    this.input.removeAttribute("aria-invalid");
  }
  #close(focus: boolean): void {
    const returnFocus = focus && this.#doc.activeElement === this.input;
    this.#editing = false;
    this.#blurPending = false;
    this.input.hidden = true;
    this.button.hidden = false;
    this.input.value = this.#title;
    this.#measure.textContent = this.#title;
    if (returnFocus) this.button.focus();
  }
  async #commit(focus: boolean): Promise<void> {
    if (!this.#editing || this.#pending || !this.#rename || this.#disposed) return;
    const name = this.input.value.trim();
    if (name === this.#title) return this.#close(focus);
    if (
      !name ||
      /[\\/:*?"<>|]/.test(name) ||
      /[. ]$/.test(name) ||
      [...name].some((c) => c.charCodeAt(0) < 32) ||
      name === "." ||
      name === ".."
    )
      return this.#showError("ファイル名に使える名前を入力してください");
    const revision = this.#revision;
    try {
      this.#pending = name;
      this.input.readOnly = true;
      this.element.setAttribute("aria-busy", "true");
      this.#indicator.dataset.pending = "true";
      this.#indicator.title = "名前を変更中";
      this.#status.textContent = "名前を変更中";
      const result = await this.#rename(name);
      if (revision === this.#revision && !this.#disposed) {
        this.#pending = result ?? name;
        this.setTitle(this.#pending);
        this.#close(focus);
      }
    } catch (error) {
      if (revision === this.#revision && !this.#disposed) this.#showError(this.#failed(error));
    } finally {
      if (revision === this.#revision) this.#clearPending();
    }
  }
  #clearPending(): void {
    this.#pending = undefined;
    this.input.readOnly = false;
    this.element.removeAttribute("aria-busy");
    delete this.#indicator.dataset.pending;
    this.#indicator.title = "";
    this.#status.textContent = "";
  }
  /** 別文書へ切り替えるとき、確定待ちと以前の改名応答を無効にする。 */
  reset(): void {
    this.#revision++;
    this.#doc.defaultView!.clearTimeout(this.#timer);
    this.#timer = undefined;
    this.#composing = false;
    this.#pointerDown = false;
    this.#close(false);
    this.#clearPending();
    this.#clearError();
  }
  get title(): string {
    return this.#title;
  }
  setTitle(title: string): void {
    if (title === this.#title && this.button.hasChildNodes()) return;
    if (title !== this.#title && title !== this.#pending) {
      this.reset();
    }
    this.#title = title;
    this.button.textContent = title;
    this.button.title = title;
    if (!this.#editing) {
      this.input.value = title;
      this.#measure.textContent = title;
    }
  }
  dispose(): void {
    this.#disposed = true;
    this.#doc.defaultView!.clearTimeout(this.#timer);
    this.#doc.removeEventListener("pointerdown", this.#onPointerDown, true);
    this.#doc.removeEventListener("pointerup", this.#onPointerUp, true);
    this.#doc.removeEventListener("pointercancel", this.#onPointerUp, true);
  }
}

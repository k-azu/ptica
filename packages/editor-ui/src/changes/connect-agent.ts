// The button of the AI tab with which the person connects an agent, while none is connected. Before anything is written,
// they see which files of their project that changes.

import type { ShowFailure } from "../failure.ts";
import { propertyIcon } from "../icon-controls.ts";
import { Popover } from "../popover.ts";
import type { AgentConnection, ConnectionFile } from "./change-source.ts";

interface ConnectAgentOptions {
  connection: AgentConnection;
  failed: ShowFailure;
  log: (what: string, error: unknown) => void;
  /** The button that had the keyboard is gone. */
  leave: () => void;
}

export class ConnectAgent {
  readonly element: HTMLButtonElement;
  readonly #options: ConnectAgentOptions;
  readonly #stop: () => void;
  #popover: Popover | undefined;
  /** Counts what the host is asked, so that only the last answer shows. */
  #asked = 0;

  constructor(doc: Document, options: ConnectAgentOptions) {
    this.#options = options;
    this.element = doc.createElement("button");
    this.element.type = "button";
    this.element.className = "pg-button pg-connect-agent";
    this.element.hidden = true;
    this.element.setAttribute("aria-haspopup", "dialog");
    this.element.append(propertyIcon(doc, "link"), "AI をつなぐ");
    this.element.addEventListener("click", () => void this.#show());
    this.#stop = options.connection.subscribe(() => void this.#update());
    void this.#update();
  }

  dispose(): void {
    this.#asked++;
    this.#stop();
    this.#popover?.close();
    this.element.remove();
  }

  async #update(): Promise<void> {
    const asked = ++this.#asked;
    try {
      const connected = await this.#options.connection.connected();
      if (asked !== this.#asked) return;
      this.element.hidden = connected;
      if (connected) this.#popover?.close();
    } catch (error) {
      this.#options.log("AI とつながっているかを確かめられませんでした", error);
    }
  }

  async #show(): Promise<void> {
    if (this.#popover) {
      this.#popover.close(true);
      return;
    }
    const asked = ++this.#asked;
    try {
      const files = await this.#options.connection.files();
      if (asked === this.#asked) this.#open(files);
    } catch (error) {
      if (asked === this.#asked) this.#options.failed("AI をつなげませんでした", error);
    }
  }

  #open(files: readonly ConnectionFile[]): void {
    const doc = this.element.ownerDocument;
    const title = "書き込むファイル";
    const popover = new Popover(this.element, {
      label: title,
      role: "dialog",
      className: "pg-connect-popover",
      onClose: () => {
        this.#popover = undefined;
      },
    });
    this.#popover = popover;
    const heading = doc.createElement("div");
    heading.className = "pg-connect-title";
    heading.setAttribute("aria-hidden", "true");
    heading.textContent = title;
    const list = doc.createElement("ul");
    list.id = `pg-connect-${crypto.randomUUID()}`;
    list.append(
      ...files.map(({ path, exists }) => {
        const row = doc.createElement("li");
        const name = doc.createElement("span");
        name.className = "pg-connect-path";
        name.textContent = path;
        const state = doc.createElement("span");
        state.className = "pg-connect-state";
        state.textContent = exists ? "変更" : "新規";
        row.append(name, state);
        return row;
      }),
    );
    const write = doc.createElement("button");
    write.type = "button";
    write.className = "pg-primary";
    write.textContent = "書き込む";
    write.addEventListener("click", () => {
      write.disabled = true;
      void this.#connect(popover);
    });
    popover.element.append(heading, list, write);
    popover.element.setAttribute("aria-describedby", list.id);
    popover.position();
    // On the window and not on its button, so that the key which opened it writes nothing while it is held.
    popover.element.tabIndex = -1;
    popover.element.focus({ preventScroll: true });
  }

  async #connect(popover: Popover): Promise<void> {
    try {
      await this.#options.connection.connect();
    } catch (error) {
      popover.close(true);
      this.#options.failed("AI をつなげませんでした", error);
      return;
    }
    popover.close();
    await this.#update();
    const { activeElement, body } = this.element.ownerDocument;
    if (this.element.hidden && (activeElement === body || activeElement === null)) this.#options.leave();
  }
}

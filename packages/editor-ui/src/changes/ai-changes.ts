// The changes of agents in the editor. It follows the host's changes and shows them in every place that tells of them: the
// list in the AI tab, the dots of the slides, the notice of a change that just arrived, and the comparison.

import { OperationError } from "@ptica/core/app-api";
import type { ShowFailure } from "../failure.ts";
import type { EditorNotice, Notices } from "../notices.ts";
import { ChangeList } from "./change-list.ts";
import type { EditorChange, EditorChangeEvent, EditorChangeSource } from "./change-source.ts";
import type { CompareView } from "./compare-view.ts";
import { ConnectAgent } from "./connect-agent.ts";

interface AiChangesOptions {
  source: EditorChangeSource;
  notices: Notices;
  failed: ShowFailure;
  log: (what: string, error: unknown) => void;
  compare: CompareView;
  /** The slides of the document. */
  slides: () => readonly { id: string }[];
  /** The slides that the person looks at: the one on the canvas, or those of the comparison that are on screen. */
  shownSlides: () => readonly string[];
  /** What the person has not looked at changed, which the dots of the slide list and of the AI tab show. */
  marked: () => void;
  undoTitle: (title: string | undefined) => void;
  /** Gives the keyboard back to the slide. */
  leave: () => void;
}

type Arrival = NonNullable<EditorChangeEvent["arrived"]>;

interface Unseen {
  readonly slides: Set<string>;
  /** What no slide holds, such as the theme. Only the comparison of the change shows it. */
  elsewhere: boolean;
}

export class AiChanges {
  readonly #options: AiChangesOptions;
  readonly #list: ChangeList;
  readonly #stop: () => void;
  readonly #connect: ConnectAgent | undefined;
  #reading: Promise<void> | undefined;
  /** Something happened that the read in progress may not have seen. */
  #again = false;
  #arrived: Arrival[] = [];
  /** What the person has not looked at of each change since it was written. A change that they looked at is not here. */
  readonly #unseen = new Map<string, Unseen>();
  /** The notice of the change that arrived last, while it can be on screen. */
  #notice: { id: string; notice: EditorNotice } | undefined;
  #compareSeq = 0;
  #eventSeq = 0;

  #disposed = false;

  constructor(doc: Document, options: AiChangesOptions) {
    this.#options = options;
    this.#list = new ChangeList(doc, { compare: (id) => void this.compare(id) });
    this.#list.render([]);
    const { connection } = options.source;
    if (connection) {
      this.#connect = new ConnectAgent(doc, { connection, failed: options.failed, log: options.log, leave: options.leave });
      this.element.append(this.#connect.element);
    }
    this.#stop = options.source.subscribe(({ arrived }) => {
      this.#eventSeq++;
      if (arrived) this.#arrived.push(arrived);
      void this.refresh();
    });
    void this.refresh();
  }

  /** The list for the AI tab. */
  get element(): HTMLElement {
    return this.#list.element;
  }

  /** The slides with content that an agent wrote and the person has not looked at since. */
  get unseen(): ReadonlySet<string> {
    return new Set([...this.#unseen.values()].flatMap(({ slides }) => [...slides]));
  }

  /** Whether the person has not looked at a change, or at a part of one. */
  get waiting(): boolean {
    return this.#unseen.size > 0;
  }

  /** The person has looked at what is on screen, so it needs no mark. */
  seen(): void {
    if (this.#look()) this.#marked();
  }

  /** Takes what is on screen out of what waits. Returns whether it held any of that. */
  #look(): boolean {
    const { compare, shownSlides } = this.#options;
    const shown = shownSlides();
    let looked = false;
    for (const [id, unseen] of this.#unseen) {
      // The comparison of a change shows the slides as that change left them, and nothing of a later one.
      if (compare.id !== undefined && compare.id !== id) continue;
      for (const slide of shown) looked = unseen.slides.delete(slide) || looked;
      if (compare.id === id && unseen.elsewhere) {
        unseen.elsewhere = false;
        looked = true;
      }
      if (!unseen.slides.size && !unseen.elsewhere) this.#unseen.delete(id);
    }
    return looked;
  }

  #marked(): void {
    this.#list.mark(this.#unseen);
    this.#options.marked();
  }

  dispose(): void {
    this.#disposed = true;
    this.#compareSeq++;
    this.#stop();
    this.#connect?.dispose();
    this.#options.undoTitle(undefined);
    // Its buttons speak of the changes of this source.
    if (this.#notice) this.#options.notices.dismiss(this.#notice.notice);
  }

  /** Shows the changes as the host has them now. The events that come during a read share the one after it. */
  refresh(): Promise<void> {
    this.#again = true;
    this.#reading ??= this.#read();
    return this.#reading;
  }

  async #read(): Promise<void> {
    const { source, compare } = this.#options;
    while (this.#again && !this.#disposed) {
      this.#again = false;
      const arrived = this.#arrived.splice(0);
      try {
        const changes = await source.list();
        const { id } = compare;
        const version = changes.find((change) => change.id === id)?.version;
        const comparison = id === undefined || version === compare.version ? undefined : await source.compare(id);
        if (this.#disposed) break;
        this.#list.render(changes);
        this.#options.undoTitle(changes.find((change) => change.latest)?.title);
        this.#mark(changes, arrived);
        this.#tell(changes, arrived);
        // The person can have opened another change, or none, during the read.
        if (id === undefined || compare.id !== id || version === compare.version) continue;
        if (comparison) compare.update(comparison);
        else compare.close();
      } catch (error) {
        // The next event asks again, and then the arrivals of this read are told too.
        this.#arrived.unshift(...arrived);
        this.#options.log("AI の変更の一覧を読めませんでした", error);
      }
    }
    // In the same step as the last look at #again, so that a call which comes now starts a read of its own.
    this.#reading = undefined;
  }

  /** Marks what arrived until the person looks at it, or it is gone from the document. */
  #mark(changes: readonly EditorChange[], arrived: readonly Arrival[]): void {
    const present = new Set(this.#options.slides().map(({ id }) => id));
    const written = new Set(changes.filter((change) => !change.undone).map(({ id }) => id));
    const marked = this.#unseen.size > 0;
    for (const { id, slides, elsewhere } of arrived) {
      const unseen = this.#unseen.get(id) ?? { slides: new Set(), elsewhere: false };
      for (const slide of slides) unseen.slides.add(slide);
      unseen.elsewhere ||= elsewhere;
      this.#unseen.set(id, unseen);
    }
    for (const [id, unseen] of this.#unseen) {
      for (const slide of unseen.slides) if (!present.has(slide)) unseen.slides.delete(slide);
      if (!written.has(id) || (!unseen.slides.size && !unseen.elsewhere)) this.#unseen.delete(id);
    }
    this.#look();
    if (marked || this.#unseen.size) this.#marked();
  }

  /**
   * Tells the person of a change that arrived, unless they are looking at it. A further write of the same change keeps
   * its notice and gives it its whole time again.
   */
  #tell(changes: readonly EditorChange[], arrived: readonly { id: string }[]): void {
    const { notices, compare } = this.#options;
    const inDocument = (id: string | undefined) => changes.find((change) => change.id === id && !change.undone);
    const change = inDocument(arrived.at(-1)?.id);
    const told = inDocument(this.#notice?.id);
    if (this.#notice && !told) {
      notices.dismiss(this.#notice.notice);
      this.#notice = undefined;
    }
    const kept = told && notices.update(this.#notice!.notice, this.#noticeOf(told), change === told);
    if (!change || change.id === compare.id || (kept && change === told)) return;
    const notice = this.#noticeOf(change);
    this.#notice = { id: change.id, notice };
    notices.show(notice);
  }

  #noticeOf({ id, title, version, latest }: EditorChange): EditorNotice {
    const actions = [{ label: "確認する", run: () => void this.compare(id) }];
    if (latest && this.#options.source.undoLatest) actions.push({ label: "元に戻す", run: () => void this.#undo(version) });
    return { kind: "change", text: `「${title}」を反映しました`, actions };
  }

  async #undo(version: number): Promise<void> {
    if (this.#disposed) return;
    try {
      if (!(await this.#options.source.undoLatest?.(version)))
        throw new OperationError("change-not-latest", "The document has changed since the change to undo.");
    } catch (error) {
      if (!this.#disposed) this.#options.failed("AI の変更を元に戻せませんでした", error);
    }
    if (!this.#disposed && this.#notice) this.#options.notices.dismiss(this.#notice.notice);
  }

  async compare(id: string): Promise<void> {
    const seq = ++this.#compareSeq;
    const eventSeq = this.#eventSeq;
    try {
      const comparison = await this.#options.source.compare(id);
      if (this.#disposed || seq !== this.#compareSeq) return;
      if (!comparison) return this.refresh();
      if (this.#notice?.id === id) this.#options.notices.dismiss(this.#notice.notice);
      this.#options.compare.open(comparison);
      // If the document changed while compare was in flight, refresh so the opened comparison catches up.
      if (this.#eventSeq !== eventSeq) void this.refresh();
    } catch (error) {
      if (this.#disposed || seq !== this.#compareSeq) return;
      this.#options.failed("AI の変更を表示できませんでした", error, {
        actions: [{ label: "もう一度", run: () => void this.compare(id) }],
      });
    }
  }
}

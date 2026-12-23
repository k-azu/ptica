// The changes of agents in the editor. It follows the host's changes and shows them in every place that tells of them: the
// list in the AI tab, the dots of the slides, the notice of a change that just arrived, and the comparison.

import type { EditorNotice, Notices } from "../notices.ts";
import { ChangeList } from "./change-list.ts";
import type { EditorChange, EditorChangeEvent, EditorChangeSource } from "./change-source.ts";
import type { CompareView } from "./compare-view.ts";

interface AiChangesOptions {
  source: EditorChangeSource;
  notices: Notices;
  compare: CompareView;
  /** The slides of the document. */
  slides: () => readonly { id: string }[];
  /** The slides that the person looks at: the one on the canvas, or those of the comparison that are on screen. */
  shownSlides: () => readonly string[];
  /** The dots changed, which the slide list shows. */
  marked: () => void;
  /** An action in a notice took the change back, and the focus went with the notice. */
  leave: () => void;
}

// Trying again does not help where the person uses what the change made, which is the usual reason.
const TAKE_BACK_FAILED = "元に戻せませんでした。AI が追加したレイアウトを使っているスライドがあれば、先に別のレイアウトに変えてください。";
const COMPARE_FAILED = "変更を表示できませんでした。もう一度お試しください。";

export class AiChanges {
  readonly #options: AiChangesOptions;
  readonly #list: ChangeList;
  readonly #stop: () => void;
  #reading: Promise<void> | undefined;
  /** Something happened that the read in progress may not have seen. */
  #again = false;
  #arrived: NonNullable<EditorChangeEvent["arrived"]>[] = [];
  /** The changes that wrote to each slide which the person has not looked at since. */
  readonly #unseen = new Map<string, Set<string>>();
  /** The notice of the change that arrived last, while it can be on screen. */
  #notice: { id: string; notice: EditorNotice } | undefined;
  #failure: EditorNotice | undefined;
  #compareSeq = 0;
  #eventSeq = 0;
  #takingBack = false;
  #disposed = false;

  constructor(doc: Document, options: AiChangesOptions) {
    this.#options = options;
    this.#list = new ChangeList(doc, { compare: (id) => void this.compare(id), takeBack: (id) => void this.takeBack(id) });
    this.#list.render([]);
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
    return new Set(this.#unseen.keys());
  }

  /** The slides on screen have been looked at, so they need no dot. */
  seen(): void {
    if (!this.#unseen.size) return;
    const before = this.#unseen.size;
    for (const slide of this.#options.shownSlides()) this.#unseen.delete(slide);
    if (this.#unseen.size < before) this.#options.marked();
  }

  dispose(): void {
    this.#disposed = true;
    this.#compareSeq++;
    this.#stop();
    // Its buttons speak of the changes of this source.
    if (this.#notice) this.#options.notices.dismiss(this.#notice.notice);
    if (this.#failure) this.#options.notices.dismiss(this.#failure);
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
        const comparison = id === undefined ? undefined : await source.compare(id);
        if (this.#disposed) break;
        this.#list.render(changes);
        this.#mark(changes, arrived);
        this.#tell(changes, arrived);
        // The person can have opened another change, or none, during the read.
        if (id === undefined || compare.id !== id) continue;
        if (comparison) compare.update(comparison);
        else compare.close();
      } catch (error) {
        // The next event asks again, and then the arrivals of this read are told too.
        this.#arrived.unshift(...arrived);
        console.error("The changes of the AI could not be read:", error);
      }
    }
    // In the same step as the last look at #again, so that a call which comes now starts a read of its own.
    this.#reading = undefined;
  }

  /** Marks the slides that agents wrote to, and takes the marks of what was taken back away. */
  #mark(changes: readonly EditorChange[], arrived: readonly { id: string; slides: readonly string[] }[]): void {
    const shown = new Set(this.#options.shownSlides());
    const present = new Set(this.#options.slides().map(({ id }) => id));
    const marked = this.#unseen.size > 0;
    for (const { id, slides } of arrived)
      for (const slide of slides) if (!shown.has(slide)) this.#unseen.set(slide, new Set(this.#unseen.get(slide)).add(id));
    const applied = new Map(
      changes.map(({ id, parts }) => [id, new Set<string>(parts.flatMap((part) => (part.applied ? part.members : [])))]),
    );
    for (const [slide, ids] of this.#unseen) {
      for (const id of ids) if (!applied.get(id)?.has(`slide:${slide}`)) ids.delete(id);
      if (!ids.size || !present.has(slide)) this.#unseen.delete(slide);
    }
    if (marked || this.#unseen.size) this.#options.marked();
  }

  /**
   * Tells the person of a change that arrived, unless they are looking at it or an error waits for them to close it. A
   * further write of the same change keeps its notice and gives it its whole time again.
   */
  #tell(changes: readonly EditorChange[], arrived: readonly { id: string }[]): void {
    const { notices, compare } = this.#options;
    const inDocument = (id: string | undefined) => changes.find((change) => change.id === id && change.parts.some((part) => part.applied));
    const change = inDocument(arrived.at(-1)?.id);
    const told = inDocument(this.#notice?.id);
    if (this.#notice && !told) {
      notices.dismiss(this.#notice.notice);
      this.#notice = undefined;
    }
    const kept = told && notices.update(this.#notice!.notice, this.#noticeOf(told), change === told);
    if (!change || change.id === compare.id || (kept && change === told) || notices.shown?.kind === "error") return;
    const notice = this.#noticeOf(change);
    this.#notice = { id: change.id, notice };
    notices.show(notice);
  }

  /** Where taking the change back can remove later edits, the notice leads to the comparison, which has room to say so. */
  #noticeOf({ id, title, parts }: EditorChange): EditorNotice {
    const look = { label: "確認する", run: () => void this.compare(id) };
    const takeBack = {
      label: "元に戻す",
      run: () =>
        void this.takeBack(id).then(() => {
          if (!this.#disposed) this.#options.leave();
        }),
    };
    return { text: `「${title}」を反映しました`, actions: parts.some((part) => part.editedSince) ? [look] : [look, takeBack] };
  }

  /** Compares the document with what taking a change back would leave. */
  async compare(id: string): Promise<void> {
    const seq = ++this.#compareSeq;
    const eventSeq = this.#eventSeq;
    try {
      const comparison = await this.#options.source.compare(id);
      if (this.#disposed || seq !== this.#compareSeq) return;
      if (!comparison) return this.refresh();
      if (this.#notice?.id === id) this.#options.notices.dismiss(this.#notice.notice);
      this.#options.compare.open(comparison);
      this.#succeeded();
      // If the document changed while compare was in flight, refresh so the opened comparison catches up.
      if (this.#eventSeq !== eventSeq) void this.refresh();
    } catch (error) {
      if (this.#disposed || seq !== this.#compareSeq) return;
      console.error("The change of the AI could not be compared:", error);
      this.#fail(COMPARE_FAILED);
    }
  }

  /** Takes a change back, whole or only the parts with the given keys. */
  async takeBack(id: string, keys?: readonly string[]): Promise<void> {
    if (this.#takingBack || this.#disposed) return;
    this.#takingBack = true;
    try {
      await this.#options.source.takeBack(id, keys);
      this.#succeeded();
    } catch (error) {
      console.error("The change of the AI could not be taken back:", error);
      this.#fail(TAKE_BACK_FAILED);
    } finally {
      this.#takingBack = false;
    }
    if (!this.#disposed) await this.refresh();
  }

  #succeeded(): void {
    if (this.#failure) this.#options.notices.dismiss(this.#failure);
    this.#failure = undefined;
  }

  /** What went wrong is written for developers, so the person reads what failed and the console keeps the reason. */
  #fail(text: string): void {
    if (this.#disposed) return;
    this.#failure = { kind: "error", text };
    this.#options.notices.show(this.#failure);
  }
}

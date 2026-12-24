// The bar that tells of a change to the file from elsewhere while the document has unsaved edits. It stays until the
// person chose what to do or the file and the edits agree again.
import { type Deck, type ImageAsset, unitsBetween } from "@ptica/core/app-api";
import type { Comparison, ComparisonWords } from "./changes/change-source.ts";
import type { CompareView } from "./changes/compare-view.ts";
import type { DocumentData } from "./document-data.ts";
import { icon } from "./editor-shell.ts";
import type { ShowFailure } from "./failure.ts";

/** The file has content that the unsaved edits do not know of, so a save would write over it. */
export interface FileConflict {
  /** Stands for the content of the file. A choice of the person goes to the host with it. */
  id: number;
  /** Whether the file opens as a document, so that it can be compared and taken. */
  readable: boolean;
  /** What a save would lose, where the host knows it. */
  changes?: FileConflictChanges;
}
export interface FileConflictChanges {
  /** The slides that were added or changed, by their numbers in the file. */
  slides: readonly number[];
  /** How many slides were deleted. */
  removed: number;
  /** Something other than the content of slides changed, such as the theme or the order of the slides. */
  rest: boolean;
}

/** What the host does for the person's choice about a conflict. Each resolves with nothing done when the file has other content by now. */
export interface FileConflictActions {
  read(id: number): Promise<DocumentData | undefined>;
  /** Shows the content of the file in place of the unsaved edits, as an edit that undo takes back. */
  take(id: number): Promise<boolean>;
  /** Saves the document over the content of the file. */
  overwrite(id: number): Promise<boolean>;
}

interface FileConflictBarOptions {
  actions: FileConflictActions;
  compare: () => CompareView;
  deck: () => Deck;
  /** The content of the file took the place of the edits. */
  taken: () => void;
  failed: ShowFailure;
  /** The bar went with the focus in it. */
  leave: () => void;
}

const WORDS: ComparisonWords = {
  name: "ファイルとの違いを確認",
  pill: "ほかの場所での変更",
  before: "編集中",
  now: "ファイル",
  missingBefore: "（編集中の文書にないスライド）",
  missingNow: "（ファイルにないスライド）",
  none: "編集中の文書とファイルに、違いはありません。",
};
/** How many slides the bar names by their numbers. */
const NAMED_SLIDES = 5;

function lostText({ changes, readable }: FileConflict): string {
  if (!readable) return "上書きすると、文書として開けない今の中身が失われます。";
  const names: string[] = [];
  if (changes?.slides.length) {
    const more = changes.slides.length - NAMED_SLIDES;
    names.push(`スライド ${changes.slides.slice(0, NAMED_SLIDES).join("、")}${more > 0 ? ` ほか ${more} 枚` : ""}`);
  }
  if (changes?.removed) names.push(`スライド ${changes.removed} 枚の削除`);
  if (changes?.rest) names.push("文書全体の設定や順序");
  return `上書きすると、ほかの場所での変更${names.length ? `（${names.join("、")}）` : ""}が失われます。`;
}

interface ShownFile {
  data: DocumentData;
  /** The URLs of its images, once they were drawn. */
  urls: Map<string, string>;
}

export class FileConflictBar {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #options: FileConflictBarOptions;
  readonly #text: HTMLElement;
  readonly #compareButton: HTMLButtonElement;
  readonly #takeButton: HTMLButtonElement;
  readonly #overwriteButton: HTMLButtonElement;
  #conflict: FileConflict | undefined;
  /** The conflict that the person closed the bar for. */
  #closed: number | undefined;
  /** A save was refused, so the bar asks before the next one writes over the file. */
  #refused = false;
  /** The file that the comparison shows. */
  #file: ShownFile | undefined;
  #reading = 0;
  #choosing = false;

  constructor(doc: Document, options: FileConflictBarOptions) {
    this.#doc = doc;
    this.#options = options;
    this.element = doc.createElement("section");
    this.element.className = "pg-problem pg-file-conflict";
    this.element.setAttribute("aria-label", "ファイルの変更");
    this.element.hidden = true;
    this.#text = doc.createElement("span");
    this.#text.setAttribute("role", "alert");
    this.#compareButton = this.#button("違いを見る", () => (this.#comparing ? this.#options.compare().close() : this.#compare()));
    this.#takeButton = this.#button("ファイルの内容にする", () => this.#take());
    this.#overwriteButton = this.#button("上書きして保存", () => this.#overwrite());
    const mark = icon(doc, "warning");
    mark.classList.add("pg-problem-mark");
    this.element.append(
      mark,
      this.#text,
      this.#compareButton,
      this.#takeButton,
      this.#overwriteButton,
      this.#button("このまま続ける", () => this.#close()),
    );
  }

  /** What the host says of the file. Undefined ends the bar, for whichever reason. */
  report(conflict: FileConflict | undefined): void {
    const before = this.#conflict;
    if (before === conflict) return;
    this.#conflict = conflict;
    if (!conflict) {
      this.#refused = false;
      this.#closed = undefined;
    }
    if (conflict?.id !== before?.id && this.#comparing) {
      if (conflict?.readable) void this.#compare();
      else this.#options.compare().close();
    }
    this.#render();
  }

  /** A save wrote nothing, since it would have written over the change. */
  refuse(): void {
    if (!this.#conflict) return;
    this.#refused = true;
    this.#closed = undefined;
    this.#render();
  }

  /** The document changed, which the comparison shows on its side. */
  documentChanged(): void {
    if (this.#file && this.#comparing) this.#options.compare().update(this.#comparison(this.#file));
  }

  /** The comparison opened or closed, by whatever way. */
  comparisonChanged(): void {
    const comparing = this.#comparing;
    this.#compareButton.setAttribute("aria-pressed", String(comparing));
    if (!comparing) this.#release();
  }

  dispose(): void {
    this.#reading++;
    this.#release();
    this.element.remove();
  }

  get #comparing(): boolean {
    const compare = this.#options.compare();
    return compare.showing && compare.id === undefined;
  }

  #render(): void {
    const conflict = this.#conflict;
    const shown = conflict !== undefined && this.#closed !== conflict.id;
    const focused = this.element.contains(this.#doc.activeElement);
    if (conflict) {
      const text = this.#refused
        ? `保存していません。${lostText(conflict)}`
        : conflict.readable
          ? "このファイルが、ほかの場所で変わりました。未保存の編集があるので、まだ読み込んでいません。"
          : "このファイルが、ほかの場所で、文書として開けないものに変わりました。未保存の編集は残っています。";
      if (this.#text.textContent !== text) this.#text.textContent = text;
      this.#compareButton.hidden = this.#takeButton.hidden = !conflict.readable;
      this.#overwriteButton.hidden = !this.#refused;
    }
    this.element.hidden = !shown;
    if (focused && !shown) this.#options.leave();
  }

  #close(): void {
    this.#closed = this.#conflict?.id;
    this.#refused = false;
    if (this.#comparing) this.#options.compare().close();
    this.#render();
  }

  async #compare(): Promise<void> {
    const { id } = this.#conflict!;
    const reading = ++this.#reading;
    try {
      const data = await this.#options.actions.read(id);
      if (reading !== this.#reading || !data || this.#conflict?.id !== id) return;
      const compare = this.#options.compare();
      const again = this.#comparing;
      this.#release();
      this.#file = { data, urls: new Map() };
      if (again) compare.update(this.#comparison(this.#file));
      else compare.open(this.#comparison(this.#file));
    } catch (error) {
      if (reading === this.#reading) this.#options.failed("ファイルとの違いを表示できませんでした", error);
    }
  }

  async #take(): Promise<void> {
    await this.#choose("ファイルの内容にできませんでした", async (id) => {
      if (await this.#options.actions.take(id)) this.#options.taken();
    });
  }

  async #overwrite(): Promise<void> {
    await this.#choose("文書を保存できませんでした", (id) => this.#options.actions.overwrite(id));
  }

  /** Runs a choice while the bar takes no other. */
  async #choose(what: string, run: (id: number) => Promise<unknown>): Promise<void> {
    if (this.#choosing || !this.#conflict) return;
    const { id } = this.#conflict;
    if (this.#comparing) this.#options.compare().close();
    this.#choosing = true;
    try {
      await run(id);
    } catch (error) {
      this.#options.failed(what, error);
    } finally {
      this.#choosing = false;
    }
  }

  #comparison({ data, urls }: ShownFile): Comparison {
    const before = this.#options.deck();
    return {
      title: "ファイルとの違い",
      words: WORDS,
      before,
      deck: data.deck,
      parts: unitsBetween(before, data.deck),
      imageUrl: ({ id, mimeType }: ImageAsset) => {
        const bytes = data.images[id];
        if (!bytes) return "";
        const url = urls.get(id) ?? URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: mimeType }));
        urls.set(id, url);
        return url;
      },
    };
  }

  #release(): void {
    for (const url of this.#file?.urls.values() ?? []) URL.revokeObjectURL(url);
    this.#file = undefined;
  }

  #button(label: string, run: () => unknown): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.className = "pg-outline";
    button.textContent = label;
    button.onclick = () => void run();
    return button;
  }
}

// The file of the document: who keeps it, and the part of the header that shows it.
import type { Deck } from "@ptica/core/app-api";
import type { DocumentData } from "./document-data.ts";
import { DocumentTitle } from "./document-title.ts";
import { decorateButton, type EditorShell } from "./editor-shell.ts";
import type { ExportedFile, PptxExport } from "./export-report.ts";
import { FILE_ADVICE, type ShowFailure } from "./failure.ts";
import type { FileConflictActions } from "./file-conflict.ts";

/** What an application around the editor does with files. Each part that it leaves out stays with the editor and the browser. */
export interface FileTransfers {
  /** Takes a file that the editor made, such as a PDF. Resolves with false when the person canceled. */
  download?(data: Uint8Array, name: string): Promise<boolean>;
  /** Makes a PPTX of the document. Resolves with what the file could not reproduce, or undefined when the person canceled. */
  exportPptx?(): Promise<PptxExport | undefined>;
  /** Asks for a format of the application's own and exports to it. Resolves with undefined when the person canceled. */
  exportOther?(): Promise<ExportedFile | undefined>;
  /** Asks for another document, to take masters from. */
  loadDocumentSource?(): Promise<DocumentData | undefined>;
}

/**
 * The application has its own title, save command, undo history and file commands for the document, as VS Code has. The
 * header shows none of them.
 */
export interface ApplicationFiles extends FileTransfers {
  readonly owner: "application";
  /** Lets the person choose what to do about a change to the file from elsewhere, which setFileState tells of. */
  readonly conflict?: FileConflictActions;
}

/** The header shows the name, the save state, the undo history and the file commands, and the application carries them out. */
export interface EditorFiles extends FileTransfers {
  readonly owner: "editor";
  // oxlint-disable-next-line typescript/no-invalid-void-type -- a host's function may finish without a value.
  save(): void | Promise<unknown>;
  /** Takes the name without its extension. A failure is an exception, and the result is the name as it was stored. */
  // oxlint-disable-next-line typescript/no-invalid-void-type -- a host's function may finish without a value.
  rename?(name: string): Promise<string | void>;
  newDocument?(): void;
  open?(): void;
  importPptx?(): void;
}

export type StandardEditorFiles = ApplicationFiles | EditorFiles;

interface DocumentFileOptions {
  shell: EditorShell;
  files: StandardEditorFiles | undefined;
  title: string;
  /** The document as it is now. It is another object after every edit. */
  deck(): Deck;
  /** The document as a .ptica file. */
  save(): Uint8Array;
  open(bytes: Uint8Array, title: string): Promise<void>;
  failed: ShowFailure;
  /** The text under the name that could not be used. */
  renameFailed(error: unknown): string;
}

export class DocumentFile {
  readonly #doc: Document;
  readonly #options: DocumentFileOptions;
  readonly #title: DocumentTitle | undefined;
  readonly #label: HTMLElement | undefined;
  /** The parts of the header that may leave it for its menu, the first one first. */
  readonly controls: readonly HTMLElement[] = [];
  #name: string;
  #saving = false;
  /** Whether the application's file lacks changes, once it said so. */
  #dirty: boolean | undefined;
  /** Of a file that the browser downloads: the document as it was last saved or opened. */
  #saved: { deck: Deck; downloaded: boolean };
  #disposed = false;

  constructor(options: DocumentFileOptions) {
    const { shell, files } = options;
    this.#options = options;
    this.#doc = shell.header.ownerDocument;
    this.#name = options.title;
    this.#saved = { deck: options.deck(), downloaded: false };
    if (files?.owner === "application") return;
    const menu = shell.menu(shell.file, "ファイル", "file", { chevron: true });
    const item = (label: string, run: () => void) => menu.append(this.#button(label, run));
    if (files?.newDocument) item("新しい文書", () => files.newDocument!());
    if (!files) item("文書を開く", () => this.#choose());
    else if (files.open) item("文書を開く", () => files.open!());
    if (files?.importPptx) item("PPTX を取り込む", () => files.importPptx!());
    menu.parentElement!.hidden = !menu.childElementCount;
    const rename = files ? files.rename && ((name: string) => files.rename!(name)) : async () => {};
    this.#title = new DocumentTitle(this.#doc, options.title, rename, options.renameFailed);
    const button = this.#button("保存", () => void this.save());
    decorateButton(button, "save", "保存");
    this.#label = this.#doc.createElement("span");
    this.#label.className = "pg-save-state";
    this.#label.setAttribute("role", "status");
    const save = this.#doc.createElement("div");
    save.className = "pg-save";
    save.append(button, this.#label);
    shell.file.append(this.#title.element, save, shell.history);
    this.controls = [menu.parentElement!, save];
    shell.actions.before(shell.file);
  }

  get title(): string {
    return this.#title?.title ?? this.#name;
  }

  /** What the application reports of its file. */
  report(state: { title?: string; dirty?: boolean; saving?: boolean }): void {
    if (state.title !== undefined) {
      this.#name = state.title;
      this.#title?.setTitle(state.title);
    }
    if (state.dirty !== undefined && this.#options.files) this.#dirty = state.dirty;
    if (state.saving !== undefined) this.#saving = state.saving;
    this.update();
  }

  /** Another document takes the place of the one shown, so a name being typed goes. */
  reset(): void {
    this.#title?.reset();
  }

  /** The document shown is the one of a file that was just opened. */
  opened(title: string | undefined): void {
    this.#saved = { deck: this.#options.deck(), downloaded: false };
    this.report(title === undefined ? {} : { title });
  }

  update(): void {
    if (!this.#label) return;
    const state = this.#state();
    if (this.#label.textContent !== state) this.#label.textContent = state;
  }

  #state(): string {
    if (this.#saving) return "保存中…";
    if (this.#options.files) return this.#dirty === undefined ? "" : this.#dirty ? "未保存" : "保存済み";
    if (this.#options.deck() !== this.#saved.deck) return "未保存";
    return this.#saved.downloaded ? "保存済み" : "";
  }

  async save(): Promise<void> {
    const { files } = this.#options;
    if (this.#saving || this.#disposed || files?.owner === "application") return;
    this.#saving = true;
    this.update();
    try {
      if (files) await files.save();
      else {
        const deck = this.#options.deck();
        await this.download(this.#options.save(), `${this.title}.ptica`, "application/zip");
        this.#saved = { deck, downloaded: true };
      }
    } catch (error) {
      this.#options.failed("文書を保存できませんでした", error, { actions: [{ label: "もう一度", run: () => void this.save() }] });
    } finally {
      this.#saving = false;
      if (!this.#disposed) this.update();
    }
  }

  /** Gives the person a file. Resolves with false when they canceled. */
  async download(data: Uint8Array, name: string, mimeType: string): Promise<boolean> {
    const { files } = this.#options;
    if (files?.download) return files.download(data, name);
    const url = URL.createObjectURL(new Blob([data as Uint8Array<ArrayBuffer>], { type: mimeType }));
    const link = this.#doc.createElement("a");
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return true;
  }

  dispose(): void {
    this.#disposed = true;
    this.#title?.dispose();
  }

  #choose(): void {
    const input = this.#doc.createElement("input");
    input.type = "file";
    input.accept = ".ptica";
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      if (!file) return;
      void file
        .arrayBuffer()
        .then((data) => {
          if (!this.#disposed) return this.#options.open(new Uint8Array(data), file.name.replace(/\.ptica$/i, ""));
        })
        .catch((error) =>
          this.#options.failed("文書を開けませんでした", error, {
            advice: FILE_ADVICE,
            actions: [{ label: "選び直す", run: () => this.#choose() }],
          }),
        );
    });
    input.click();
  }

  #button(label: string, run: () => void): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.addEventListener("click", run);
    return button;
  }
}

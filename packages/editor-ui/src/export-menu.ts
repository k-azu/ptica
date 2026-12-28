// Everything that the editor exports: the menu of the header, how far an export is, and how it ended.
import type { SlideCanvas } from "@ptica/canvas";
import type { FontCheckOptions } from "@ptica/core/app-api";
import { writeZip, type ZipEntries } from "@ptica/zip";
import type { DocumentFile, FileTransfers } from "./document-file.ts";
import type { EditorSdk } from "./editor-sdk.ts";
import { type EditorShell, STAYS_OPEN, setText } from "./editor-shell.ts";
import type { NameOf } from "./element-names.ts";
import { type ExportedFile, type ExportLoss, ExportReport, exportLosses, type PptxExport } from "./export-report.ts";
import type { ShowFailure } from "./failure.ts";
import { nameIcon } from "./icon-controls.ts";
import type { EditorNotice } from "./notices.ts";

const PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
const LABEL = "書き出す";
const OTHER = "ほかの形式";

interface ExportMenuOptions {
  shell: EditorShell;
  canvas: SlideCanvas;
  sdk: EditorSdk;
  file: DocumentFile;
  transfers: FileTransfers | undefined;
  fonts(): FontCheckOptions | undefined;
  nameOf: NameOf;
  notify(notice: EditorNotice): void;
  failed: ShowFailure;
  /** Shows the document again, in place of a comparison that lies over it. */
  showDocument(): void;
  /** The words of the button changed. */
  shown?(): void;
}

type Progress = (current: number, total: number) => void;
type SlideChoice = { readonly includeHidden: boolean };

export class ExportMenu {
  readonly #options: ExportMenuOptions;
  readonly #doc: Document;
  readonly #button: HTMLElement;
  readonly #panel: HTMLElement;
  /** The exports of all slides, each with the name of its format. */
  readonly #all: { readonly button: HTMLButtonElement; readonly format: string }[] = [];
  readonly #hidden: HTMLButtonElement;
  #running = false;
  #report: ExportReport | undefined;
  #disposed = false;

  constructor(options: ExportMenuOptions) {
    const { shell, canvas, transfers } = options;
    this.#options = options;
    this.#doc = shell.header.ownerDocument;
    this.#panel = shell.menu(shell.actions, LABEL, "download", { chevron: true });
    this.#button = this.#panel.previousElementSibling as HTMLElement;
    this.#item("PowerPoint（.pptx）", () => this.pptx());
    this.#allSlides("PDF", async (progress, options) =>
      this.#download(await canvas.output.exportPdf(undefined, progress, options), "slides.pdf", "application/pdf"),
    );
    this.#allSlides("PNG", (progress, options) => this.#pngs(progress, options));
    this.#hidden = this.#item("非表示のスライドも含める", () => {
      this.#hidden.setAttribute("aria-pressed", String(!this.#includeHidden));
      this.update();
    });
    this.#hidden.setAttribute("aria-pressed", "false");
    this.#hidden.setAttribute(STAYS_OPEN, "");
    this.#item("PNG　このスライド", () =>
      this.#run("PNG", async () => this.#download(await canvas.output.renderSlidePng(), "slide.png", "image/png")),
    );
    this.update();
    if (!transfers?.exportOther) return;
    const separator = this.#doc.createElement("div");
    separator.setAttribute("role", "separator");
    this.#panel.append(separator);
    this.#item("ほかの形式…", () => this.#run(OTHER, () => transfers.exportOther!()));
  }

  /** The menu in the header. */
  get control(): HTMLElement {
    return this.#panel.parentElement!;
  }

  get #includeHidden(): boolean {
    return this.#hidden.getAttribute("aria-pressed") === "true";
  }

  /** Says which slides the exports take. A document with hidden slides offers to take those too. */
  update(): void {
    const { slides } = this.#options.canvas.editor.deck;
    const shown = slides.filter(({ hidden }) => !hidden).length;
    const all = shown === slides.length || this.#includeHidden;
    this.#hidden.hidden = shown === slides.length;
    for (const { button, format } of this.#all) {
      setText(button, `${format}　${all ? "全スライド" : `非表示を除く${shown}枚`}`);
      button.disabled = this.#running || (!all && !shown);
    }
  }

  pptx(): Promise<void> {
    return this.#run("PowerPoint", () => this.#pptx());
  }

  /** Says that a file was made, with the number of things that a PPTX does not reproduce and the way to their list. */
  show(made: ExportedFile): void {
    this.closeReport();
    const text = `${"format" in made ? made.format : "PowerPoint"} を書き出しました`;
    const losses = "format" in made ? [] : exportLosses(made, this.#options.nameOf);
    this.#options.notify(
      losses.length
        ? {
            text: `${text}。再現できなかったもの ${losses.length} 件`,
            actions: [{ label: "一覧を見る", run: () => this.#showReport(losses) }],
            // The count and the way to the list are nowhere else.
            duration: 0,
          }
        : { text },
    );
  }

  closeReport(): void {
    this.#report?.close();
  }

  dispose(): void {
    this.#disposed = true;
    this.closeReport();
  }

  /** Runs one export at a time, with its progress on the button. It resolves with false or undefined when the person canceled it. */
  async #run(name: string, make: (progress: Progress) => Promise<ExportedFile | boolean | undefined>): Promise<void> {
    if (this.#running) return;
    this.#running = true;
    this.#show("書き出し中");
    try {
      const made = await make((current, total) => this.#show(`書き出し中 ${current} / ${total}`));
      if (!this.#disposed && made) this.show(made === true ? { format: name } : made);
    } catch (error) {
      if (this.#disposed) return;
      const again = { label: "もう一度", run: () => void this.#run(name, make) };
      this.#options.failed(`${name === OTHER ? "ファイル" : `${name} `}を書き出せませんでした`, error, { actions: [again] });
    } finally {
      this.#running = false;
      this.#show(LABEL);
    }
  }

  #show(label: string): void {
    nameIcon(this.#button, label);
    this.#button.querySelector(".pg-button-label")!.textContent = label;
    this.#button.toggleAttribute("data-running", this.#running);
    for (const item of this.#panel.querySelectorAll("button")) item.disabled = this.#running;
    this.update();
    this.#options.shown?.();
  }

  async #pptx(): Promise<PptxExport | undefined> {
    const { canvas, sdk, file, transfers, fonts } = this.#options;
    if (transfers?.exportPptx) return transfers.exportPptx();
    // The Editor holds the stored form, which this returns as it is, with the type of the SDK.
    const deck = sdk.storeDocument(canvas.editor.deck, { validate: false });
    const checked = fonts();
    const { data, diagnostics } = await sdk.exportPptx(deck, canvas.images.store, {
      ...(checked && { fonts: checked }),
      drawStaticImages: canvas.output.drawStaticImages,
    });
    return (await this.#download(data, `${file.title}.pptx`, PPTX_MIME)) ? { deck, diagnostics } : undefined;
  }

  /** An editor that was closed meanwhile gives no file. */
  async #download(data: Uint8Array, name: string, mimeType: string): Promise<boolean> {
    return !this.#disposed && this.#options.file.download(data, name, mimeType);
  }

  async #pngs(progress: Progress, options: SlideChoice): Promise<boolean> {
    const { canvas } = this.#options;
    // The names carry the numbers of the slides, so those left out leave gaps.
    const { slides } = canvas.editor.deck;
    const pictures = await canvas.output.renderSlidePngs(undefined, progress, options);
    const digits = String(slides.length).length;
    const name = (id: string) => `slide-${String(slides.findIndex((slide) => slide.id === id) + 1).padStart(digits, "0")}.png`;
    // PNG is compressed already.
    const entries: ZipEntries = Object.fromEntries(pictures.map(({ slideId, data }) => [name(slideId), [data, { level: 0 }]]));
    return this.#download(writeZip(entries), "slides.zip", "application/zip");
  }

  #showReport(losses: readonly ExportLoss[]): void {
    this.closeReport();
    const report = new ExportReport(this.#doc, losses, {
      go: (loss) => this.#go(loss),
      closed: () => {
        this.#report = undefined;
        if (this.#doc.activeElement === this.#doc.body) this.#options.canvas.focus();
      },
    });
    this.#report = report;
    this.#options.shell.workspace.append(report.element);
    report.focus();
  }

  #go({ slideId, elementId }: ExportLoss): void {
    const { canvas, notify, showDocument } = this.#options;
    showDocument();
    const { slides } = canvas.editor.deck;
    const index = slides.findIndex((slide) => slide.id === slideId);
    if (index < 0) {
      notify({ text: "このスライドは、書き出したあとに削除されました" });
      return;
    }
    if (canvas.state.busy) return;
    canvas.exitMode("text");
    canvas.selectSlide(index);
    if (!elementId || !slides[index]!.elements.some((element) => element.id === elementId)) return;
    canvas.select([elementId]);
    canvas.view.reveal([elementId]);
  }

  #allSlides(format: string, make: (progress: Progress, options: SlideChoice) => Promise<boolean>): void {
    const button = this.#item("", () => {
      // An export that failed runs again with what the person chose for it.
      const options = { includeHidden: this.#includeHidden };
      return this.#run(format, (progress) => make(progress, options));
    });
    this.#all.push({ button, format });
  }

  #item(label: string, run: () => unknown): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.addEventListener("click", () => void run());
    this.#panel.append(button);
    return button;
  }
}
